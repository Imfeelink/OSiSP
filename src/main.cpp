// Лабораторная работа №4, вариант 13.
// Модель «Писатели–читатели»: общая таблица из 100 записей, доступ через
// один Mutex с ограниченным временем ожидания (тайм-аутом).
//
// Сборка (MSYS2 UCRT64):
//   g++ -std=c++17 -O2 -Wall -Wextra -o lab4.exe src/main.cpp

#define WIN32_LEAN_AND_MEAN
#include <windows.h>
#include <mmsystem.h>

#include <cstdio>
#include <cstdlib>
#include <cstring>
#include <cstdint>
#include <cerrno>
#include <string>
#include <vector>

// ---------------------------------------------------------------------------
// Индивидуальные параметры (вариант 13, STUDENT_ID = 61)
// ---------------------------------------------------------------------------
static const int      VARIANT_ID          = 13;
static const int      STUDENT_ID          = 61;
static const int      BASE_OPERATIONS     = 200;
static const int      STUDENT_OPERATIONS  = BASE_OPERATIONS + STUDENT_ID * 5; // 505
static const uint32_t STUDENT_SEED        = 1000u + (uint32_t)STUDENT_ID * 97u; // 6917

// ---------------------------------------------------------------------------
// Конфигурация запуска
// ---------------------------------------------------------------------------
struct Config {
    int      readers;
    int      writers;
    int      records;
    int      ops;          // операций на каждого участника
    int      timeoutMs;    // тайм-аут ожидания мьютекса
    int      readMs;       // длительность чтения (моделируется Sleep)
    int      writeMs;      // длительность записи (моделируется Sleep)
    int      maxMs;        // максимальная длительность эксперимента
    uint32_t seed;
    bool     quiet;
    std::string jsonPath;
};

static Config g_cfg;

// Временный перевод системного таймера на 1 мс, чтобы Sleep(2)/Sleep(5)
// моделировали именно указанную длительность, а не шаг ~15.6 мс.
struct TimerResolution {
    TimerResolution() { timeBeginPeriod(1); }
    ~TimerResolution() { timeEndPeriod(1); }
};

// ---------------------------------------------------------------------------
// Общие ресурсы
// ---------------------------------------------------------------------------
struct SharedRecord {
    int      A;
    int      B;      // должно быть B = 2 * A
    int      C;      // должно быть C = 3 * A
    unsigned version;
};

static std::vector<SharedRecord> g_table;
static HANDLE                    g_mutex = nullptr;
static CRITICAL_SECTION          g_logCs;
static bool                      g_logEnabled = true;

// ---------------------------------------------------------------------------
// Время
// ---------------------------------------------------------------------------
static LARGE_INTEGER g_freq;
static double        g_startMs = 0.0;

static double qpcMs() {
    LARGE_INTEGER c;
    QueryPerformanceCounter(&c);
    return (double)c.QuadPart * 1000.0 / (double)g_freq.QuadPart;
}

static double relMs() {
    return qpcMs() - g_startMs;
}

// ---------------------------------------------------------------------------
// Диагностика и потокобезопасный журнал
// ---------------------------------------------------------------------------
static void reportWinError(const char* func) {
    DWORD err = GetLastError();
    char* msg = nullptr;
    DWORD n = FormatMessageA(
        FORMAT_MESSAGE_ALLOCATE_BUFFER | FORMAT_MESSAGE_FROM_SYSTEM |
            FORMAT_MESSAGE_IGNORE_INSERTS,
        nullptr, err, MAKELANGID(LANG_ENGLISH, SUBLANG_ENGLISH_US),
        (LPSTR)&msg, 0, nullptr);
    const char* text = (msg && n > 0) ? msg : "(no description)";
    std::printf("[ERROR] %s GetLastError=%lu text=%s\n", func, (unsigned long)err, text);
    std::fflush(stdout);
    if (msg) LocalFree(msg);
}

// Журнал защищён отдельной критической секцией: несколько рабочих потоков
// пишут в один stdout. Порядок захвата: сначала g_mutex (если он удерживается),
// затем g_logCs; обратного порядка нигде нет, поэтому взаимной блокировки нет.
static void logEvent(const char* who, DWORD tid, const char* event,
                     int record, const char* state, const char* extra = nullptr) {
    if (!g_logEnabled) return;
    EnterCriticalSection(&g_logCs);
    unsigned long long t = (unsigned long long)relMs();
    std::printf("[%06llu ms] %-3s TID=%5lu %-9s", t, who, (unsigned long)tid, event);
    if (record >= 0) std::printf(" RECORD=%d", record);
    std::printf(" STATE=%s", state);
    if (extra && *extra) std::printf(" %s", extra);
    std::printf("\n");
    std::fflush(stdout);
    LeaveCriticalSection(&g_logCs);
}

// ---------------------------------------------------------------------------
// Генератор случайных чисел (детерминированный LCG)
// ---------------------------------------------------------------------------
static uint32_t nextRand(uint32_t& state) {
    state = state * 1664525u + 1013904223u;
    return state;
}

// ---------------------------------------------------------------------------
// Участник
// ---------------------------------------------------------------------------
struct Participant {
    int      id;
    bool     writer;
    int      ops;
    uint32_t rng;
    HANDLE   thread;
    DWORD    tid;
    char     label[8];

    unsigned long long attempts;
    unsigned long long successes;
    unsigned long long timeouts;
    double             totalWaitMs;
    double             totalWaitSuccessMs;
    double             maxWaitMs;
};

// ---------------------------------------------------------------------------
// Глобальные счётчики инвариантов (обновляются под g_mutex)
// ---------------------------------------------------------------------------
static volatile LONG g_stop = 0;
static long long g_inside = 0;              // сколько потоков внутри мьютекса
static long long g_maxInside = 0;           // максимум одновременных доступов
static long long g_consistencyViolations = 0;
static long long g_exclusionViolations = 0;
static long long g_abandoned = 0;
static long long g_releaseFailures = 0;
static long long g_waitFailures = 0;
static long long g_accountingViolations = 0;
static long long g_resourceViolations = 0;

// ---------------------------------------------------------------------------
// Рабочий поток
// ---------------------------------------------------------------------------
static DWORD WINAPI participantThread(LPVOID param) {
    Participant* p = (Participant*)param;
    p->tid = GetCurrentThreadId();

    logEvent(p->label, p->tid, "START", -1, "IDLE",
             p->writer ? "KIND=WRITER" : "KIND=READER");

    for (int i = 0; i < p->ops; ++i) {
        if (InterlockedCompareExchange(&g_stop, 0, 0) != 0) break;

        // Выбор записи и (для писателя) нового значения до ожидания мьютекса.
        int rec = (int)(nextRand(p->rng) % (uint32_t)g_cfg.records);
        int newA = p->writer ? (int)(nextRand(p->rng) % 100000u) : 0;

        char extra[256];
        std::snprintf(extra, sizeof(extra), "ATTEMPT=%d TIMEOUT_MS=%d",
                      i + 1, g_cfg.timeoutMs);
        logEvent(p->label, p->tid, "WAIT", rec, "WAITING", extra);

        double t0 = relMs();
        DWORD wr = WaitForSingleObject(g_mutex, (DWORD)g_cfg.timeoutMs);
        double waitMs = relMs() - t0;

        p->attempts++;
        p->totalWaitMs += waitMs;
        if (waitMs > p->maxWaitMs) p->maxWaitMs = waitMs;

        if (wr == WAIT_OBJECT_0 || wr == WAIT_ABANDONED) {
            if (wr == WAIT_ABANDONED) g_abandoned++;

            // Инвариант взаимного исключения: внутри мьютекса должен быть
            // ровно один поток.
            if (g_inside != 0) g_exclusionViolations++;
            g_inside++;
            if (g_inside > g_maxInside) g_maxInside = g_inside;

            p->successes++;
            p->totalWaitSuccessMs += waitMs;

            logEvent(p->label, p->tid, "ACQUIRED", rec,
                     p->writer ? "WRITING" : "READING");

            if (p->writer) {
                if (g_cfg.writeMs > 0) Sleep((DWORD)g_cfg.writeMs);

                SharedRecord& r = g_table[rec];
                r.A = newA;
                r.B = newA * 2;
                r.C = newA * 3;
                r.version++;

                bool ok = (r.B == 2 * r.A && r.C == 3 * r.A);
                if (!ok) g_consistencyViolations++;

                std::snprintf(extra, sizeof(extra), "A=%d B=%d C=%d VER=%u",
                              r.A, r.B, r.C, r.version);
                logEvent(p->label, p->tid, ok ? "WRITE" : "WRITE_INVARIANT_FAIL",
                         rec, "WRITING", extra);
            } else {
                if (g_cfg.readMs > 0) Sleep((DWORD)g_cfg.readMs);

                SharedRecord r = g_table[rec];
                bool ok = (r.B == 2 * r.A && r.C == 3 * r.A);
                if (!ok) g_consistencyViolations++;

                std::snprintf(extra, sizeof(extra), "A=%d B=%d C=%d VER=%u",
                              r.A, r.B, r.C, r.version);
                logEvent(p->label, p->tid, ok ? "READ" : "READ_INVARIANT_FAIL",
                         rec, "READING", extra);
            }

            logEvent(p->label, p->tid, "RELEASED", rec, "IDLE");

            g_inside--;
            if (!ReleaseMutex(g_mutex)) {
                g_releaseFailures++;
                reportWinError("ReleaseMutex");
            }
        } else if (wr == WAIT_TIMEOUT) {
            p->timeouts++;
            logEvent(p->label, p->tid, "TIMEOUT", rec, "IDLE", extra);
        } else {
            g_waitFailures++;
            reportWinError("WaitForSingleObject");
            logEvent(p->label, p->tid, "WAIT_FAILED", rec, "IDLE", extra);
            break;
        }
    }

    logEvent(p->label, p->tid, "FINISHED", -1, "FINISHED",
             p->writer ? "KIND=WRITER" : "KIND=READER");
    return 0;
}

// ---------------------------------------------------------------------------
// Разбор аргументов
// ---------------------------------------------------------------------------
static void printUsage() {
    std::printf(
        "Usage: lab4.exe [options]\n"
        "  --readers N      number of reader threads (default 3)\n"
        "  --writers N      number of writer threads (default 2)\n"
        "  --records N      number of table records (default 100)\n"
        "  --ops N          operations per participant (default 200)\n"
        "  --timeout-ms N   mutex wait timeout in ms (default 10)\n"
        "  --read-ms N      simulated read duration in ms (default 2)\n"
        "  --write-ms N     simulated write duration in ms (default 4)\n"
        "  --seed N         RNG seed (default 1; --individual sets 6917)\n"
        "  --individual     use STUDENT_ID parameters: ops=505, seed=6917\n"
        "  --max-ms N       maximum experiment duration (default 120000)\n"
        "  --quiet          disable event log (summary is still printed)\n"
        "  --json FILE      write experiment results to JSON file\n"
        "  --help           show this help\n");
}

static bool parseInt(const char* s, long long lo, long long hi, int& out) {
    errno = 0;
    char* end = nullptr;
    long long v = std::strtoll(s, &end, 10);
    if (end == s || *end != '\0' || errno != 0 || v < lo || v > hi) return false;
    out = (int)v;
    return true;
}

static bool parseU32(const char* s, uint32_t& out) {
    errno = 0;
    char* end = nullptr;
    unsigned long long v = std::strtoull(s, &end, 10);
    if (end == s || *end != '\0' || errno != 0 || v > 0xFFFFFFFFull) return false;
    out = (uint32_t)v;
    return true;
}

static bool wantArg(int argc, char** argv, int& i, const char* name, const char*& value) {
    if (std::strcmp(argv[i], name) == 0) {
        if (i + 1 >= argc) {
            std::printf("Error: option %s requires a value\n", name);
            return false;
        }
        value = argv[++i];
        return true;
    }
    return false;
}

// ---------------------------------------------------------------------------
// Запись JSON
// ---------------------------------------------------------------------------
struct Metrics {
    unsigned long long attempts;
    unsigned long long successes;
    unsigned long long timeouts;
    unsigned long long readerSuccesses;
    unsigned long long writerSuccesses;
    unsigned long long readerTimeouts;
    unsigned long long writerTimeouts;
    double avgWaitMs;
    double avgWaitSuccessMs;
    double maxWaitMs;
    double totalMs;
    double throughput;
    long long totalViolations;
};

static bool writeJson(const char* path, const std::vector<Participant>& parts,
                      const Metrics& m) {
    FILE* f = std::fopen(path, "w");
    if (!f) {
        std::printf("[ERROR] cannot open JSON file for writing: %s\n", path);
        return false;
    }
    std::fprintf(f, "{\n");
    std::fprintf(f, "  \"lab\": 4,\n");
    std::fprintf(f, "  \"variant\": %d,\n", VARIANT_ID);
    std::fprintf(f, "  \"studentId\": %d,\n", STUDENT_ID);
    std::fprintf(f, "  \"seed\": %u,\n", (unsigned)g_cfg.seed);
    std::fprintf(f, "  \"readers\": %d,\n", g_cfg.readers);
    std::fprintf(f, "  \"writers\": %d,\n", g_cfg.writers);
    std::fprintf(f, "  \"records\": %d,\n", g_cfg.records);
    std::fprintf(f, "  \"opsPerParticipant\": %d,\n", g_cfg.ops);
    std::fprintf(f, "  \"timeoutMs\": %d,\n", g_cfg.timeoutMs);
    std::fprintf(f, "  \"readMs\": %d,\n", g_cfg.readMs);
    std::fprintf(f, "  \"writeMs\": %d,\n", g_cfg.writeMs);
    std::fprintf(f, "  \"attempts\": %llu,\n", m.attempts);
    std::fprintf(f, "  \"successes\": %llu,\n", m.successes);
    std::fprintf(f, "  \"timeouts\": %llu,\n", m.timeouts);
    std::fprintf(f, "  \"readerSuccesses\": %llu,\n", m.readerSuccesses);
    std::fprintf(f, "  \"writerSuccesses\": %llu,\n", m.writerSuccesses);
    std::fprintf(f, "  \"readerTimeouts\": %llu,\n", m.readerTimeouts);
    std::fprintf(f, "  \"writerTimeouts\": %llu,\n", m.writerTimeouts);
    std::fprintf(f, "  \"avgWaitMs\": %.4f,\n", m.avgWaitMs);
    std::fprintf(f, "  \"avgWaitSuccessMs\": %.4f,\n", m.avgWaitSuccessMs);
    std::fprintf(f, "  \"maxWaitMs\": %.4f,\n", m.maxWaitMs);
    std::fprintf(f, "  \"totalMs\": %.4f,\n", m.totalMs);
    std::fprintf(f, "  \"throughputOpsPerSec\": %.4f,\n", m.throughput);
    std::fprintf(f, "  \"maxConcurrentAccess\": %lld,\n", g_maxInside);
    std::fprintf(f, "  \"violations\": {\n");
    std::fprintf(f, "    \"consistency\": %lld,\n", g_consistencyViolations);
    std::fprintf(f, "    \"mutualExclusion\": %lld,\n", g_exclusionViolations);
    std::fprintf(f, "    \"abandoned\": %lld,\n", g_abandoned);
    std::fprintf(f, "    \"releaseFailures\": %lld,\n", g_releaseFailures);
    std::fprintf(f, "    \"waitFailures\": %lld,\n", g_waitFailures);
    std::fprintf(f, "    \"accounting\": %lld,\n", g_accountingViolations);
    std::fprintf(f, "    \"resources\": %lld,\n", g_resourceViolations);
    std::fprintf(f, "    \"total\": %lld\n", m.totalViolations);
    std::fprintf(f, "  },\n");
    std::fprintf(f, "  \"participants\": [\n");
    for (size_t i = 0; i < parts.size(); ++i) {
        const Participant& p = parts[i];
        double avg = p.attempts ? p.totalWaitMs / (double)p.attempts : 0.0;
        std::fprintf(f,
            "    {\"id\": %d, \"kind\": \"%s\", \"tid\": %lu, "
            "\"attempts\": %llu, \"successes\": %llu, \"timeouts\": %llu, "
            "\"avgWaitMs\": %.4f, \"maxWaitMs\": %.4f}%s\n",
            p.id, p.writer ? "WRITER" : "READER", (unsigned long)p.tid,
            p.attempts, p.successes, p.timeouts, avg, p.maxWaitMs,
            (i + 1 < parts.size()) ? "," : "");
    }
    std::fprintf(f, "  ]\n}\n");
    std::fclose(f);
    return true;
}

// ---------------------------------------------------------------------------
// main
// ---------------------------------------------------------------------------
int main(int argc, char** argv) {
    Config cfg;
    cfg.readers = 3;
    cfg.writers = 2;
    cfg.records = 100;
    cfg.ops = BASE_OPERATIONS;
    cfg.timeoutMs = 10;
    cfg.readMs = 2;
    cfg.writeMs = 5;
    cfg.maxMs = 120000;
    cfg.seed = 1;
    cfg.quiet = false;

    bool individual = false;
    bool opsSet = false;
    bool seedSet = false;

    for (int i = 1; i < argc; ++i) {
        const char* a = argv[i];
        const char* v = nullptr;

        if (std::strcmp(a, "--help") == 0 || std::strcmp(a, "-h") == 0) {
            printUsage();
            return 0;
        } else if (std::strcmp(a, "--quiet") == 0) {
            cfg.quiet = true;
        } else if (std::strcmp(a, "--individual") == 0) {
            individual = true;
        } else if (wantArg(argc, argv, i, a, v)) {
            // Сюда попадают только --option value; v уже указывает на значение.
            bool ok = true;
            if (std::strcmp(a, "--readers") == 0) {
                ok = parseInt(v, 1, 64, cfg.readers);
            } else if (std::strcmp(a, "--writers") == 0) {
                ok = parseInt(v, 0, 64, cfg.writers);
            } else if (std::strcmp(a, "--records") == 0) {
                ok = parseInt(v, 1, 1000000, cfg.records);
            } else if (std::strcmp(a, "--ops") == 0) {
                ok = parseInt(v, 1, 100000000, cfg.ops);
                opsSet = ok;
            } else if (std::strcmp(a, "--timeout-ms") == 0) {
                ok = parseInt(v, 0, 3600000, cfg.timeoutMs);
            } else if (std::strcmp(a, "--read-ms") == 0) {
                ok = parseInt(v, 0, 60000, cfg.readMs);
            } else if (std::strcmp(a, "--write-ms") == 0) {
                ok = parseInt(v, 0, 60000, cfg.writeMs);
            } else if (std::strcmp(a, "--max-ms") == 0) {
                ok = parseInt(v, 1000, 86400000, cfg.maxMs);
            } else if (std::strcmp(a, "--seed") == 0) {
                ok = parseU32(v, cfg.seed);
                seedSet = ok;
            } else if (std::strcmp(a, "--json") == 0) {
                cfg.jsonPath = v;
            } else {
                std::printf("Error: unknown option %s\n", a);
                return 1;
            }
            if (!ok) {
                std::printf("Error: invalid value for %s: %s\n", a, v);
                return 1;
            }
        } else {
            std::printf("Error: unknown option %s\n", a);
            printUsage();
            return 1;
        }
    }

    if (individual) {
        if (!opsSet) cfg.ops = STUDENT_OPERATIONS;
        if (!seedSet) cfg.seed = STUDENT_SEED;
    }
    if (cfg.readers + cfg.writers > 64) {
        std::printf("Error: readers + writers must be <= 64\n");
        return 1;
    }

    g_cfg = cfg;
    g_logEnabled = !cfg.quiet;

    TimerResolution timerResolution;

    QueryPerformanceFrequency(&g_freq);

    g_mutex = CreateMutexW(nullptr, FALSE, nullptr);
    if (!g_mutex) {
        reportWinError("CreateMutexW");
        return 1;
    }
    InitializeCriticalSection(&g_logCs);

    // Инициализация таблицы детерминированными значениями.
    uint32_t initState = cfg.seed ? cfg.seed : 1u;
    g_table.resize((size_t)cfg.records);
    for (int i = 0; i < cfg.records; ++i) {
        int a = (int)(nextRand(initState) % 1000u);
        g_table[i].A = a;
        g_table[i].B = a * 2;
        g_table[i].C = a * 3;
        g_table[i].version = 0;
    }

    int total = cfg.readers + cfg.writers;
    std::vector<Participant> parts((size_t)total);
    for (int i = 0; i < total; ++i) {
        Participant& p = parts[(size_t)i];
        p.id = i + 1;
        p.writer = (i >= cfg.readers);
        p.ops = cfg.ops;
        p.thread = nullptr;
        p.tid = 0;
        p.attempts = p.successes = p.timeouts = 0;
        p.totalWaitMs = p.totalWaitSuccessMs = p.maxWaitMs = 0.0;
        std::snprintf(p.label, sizeof(p.label), "P%02d", p.id);
        p.rng = cfg.seed + 0x9E3779B9u * (uint32_t)(i + 1);
        if (p.rng == 0) p.rng = 0x1234567u;
    }

    if (!cfg.quiet) {
        std::printf("=== LAB4 variant=%d studentId=%d readers=%d writers=%d "
                    "records=%d ops=%d timeoutMs=%d readMs=%d writeMs=%d seed=%u ===\n",
                    VARIANT_ID, STUDENT_ID, cfg.readers, cfg.writers, cfg.records,
                    cfg.ops, cfg.timeoutMs, cfg.readMs, cfg.writeMs, (unsigned)cfg.seed);
        std::fflush(stdout);
    }

    g_startMs = qpcMs();

    bool createFailed = false;
    for (int i = 0; i < total; ++i) {
        parts[(size_t)i].thread = CreateThread(
            nullptr, 0, participantThread, &parts[(size_t)i], 0, nullptr);
        if (!parts[(size_t)i].thread) {
            reportWinError("CreateThread");
            createFailed = true;
            break;
        }
    }

    if (createFailed) {
        InterlockedExchange(&g_stop, 1);
        for (int i = 0; i < total; ++i) {
            if (parts[(size_t)i].thread) {
                WaitForSingleObject(parts[(size_t)i].thread, 5000);
                CloseHandle(parts[(size_t)i].thread);
            }
        }
        CloseHandle(g_mutex);
        DeleteCriticalSection(&g_logCs);
        return 1;
    }

    // Ожидание всех потоков с общим ограничением по времени.
    ULONGLONG waitBegin = GetTickCount64();
    bool timedOut = false;
    for (int i = 0; i < total; ++i) {
        ULONGLONG elapsed = GetTickCount64() - waitBegin;
        if (elapsed >= (ULONGLONG)cfg.maxMs) {
            timedOut = true;
            break;
        }
        DWORD remaining = (DWORD)((ULONGLONG)cfg.maxMs - elapsed);
        DWORD wr = WaitForSingleObject(parts[(size_t)i].thread, remaining);
        if (wr == WAIT_TIMEOUT) {
            timedOut = true;
            break;
        }
    }

    if (timedOut) {
        InterlockedExchange(&g_stop, 1);
        for (int i = 0; i < total; ++i) {
            WaitForSingleObject(parts[(size_t)i].thread, 5000);
        }
        std::printf("[ERROR] experiment exceeded maximum duration (%d ms)\n", cfg.maxMs);
        std::fflush(stdout);
        for (int i = 0; i < total; ++i) CloseHandle(parts[(size_t)i].thread);
        CloseHandle(g_mutex);
        DeleteCriticalSection(&g_logCs);
        return 3;
    }

    double totalMs = qpcMs() - g_startMs;

    for (int i = 0; i < total; ++i) CloseHandle(parts[(size_t)i].thread);

    // Итоговая проверка инвариантов.
    if (g_inside != 0) g_resourceViolations++;
    for (int i = 0; i < cfg.records; ++i) {
        const SharedRecord& r = g_table[(size_t)i];
        if (r.B != 2 * r.A || r.C != 3 * r.A) g_consistencyViolations++;
    }

    Metrics m{};
    for (int i = 0; i < total; ++i) {
        const Participant& p = parts[(size_t)i];
        m.attempts += p.attempts;
        m.successes += p.successes;
        m.timeouts += p.timeouts;
        if (p.writer) {
            m.writerSuccesses += p.successes;
            m.writerTimeouts += p.timeouts;
        } else {
            m.readerSuccesses += p.successes;
            m.readerTimeouts += p.timeouts;
        }
        if (p.attempts != (unsigned long long)p.ops) g_accountingViolations++;
        if (p.attempts != p.successes + p.timeouts) g_accountingViolations++;
    }

    double totalWaitMs = 0.0, totalWaitSuccessMs = 0.0, maxWaitMs = 0.0;
    for (int i = 0; i < total; ++i) {
        const Participant& p = parts[(size_t)i];
        totalWaitMs += p.totalWaitMs;
        totalWaitSuccessMs += p.totalWaitSuccessMs;
        if (p.maxWaitMs > maxWaitMs) maxWaitMs = p.maxWaitMs;
    }
    m.avgWaitMs = m.attempts ? totalWaitMs / (double)m.attempts : 0.0;
    m.avgWaitSuccessMs = m.successes ? totalWaitSuccessMs / (double)m.successes : 0.0;
    m.maxWaitMs = maxWaitMs;
    m.totalMs = totalMs;
    m.throughput = totalMs > 0.0 ? (double)m.successes / (totalMs / 1000.0) : 0.0;
    m.totalViolations = g_consistencyViolations + g_exclusionViolations + g_abandoned +
                        g_releaseFailures + g_waitFailures + g_accountingViolations +
                        g_resourceViolations;

    std::printf("=== RESULT ===\n");
    std::printf("VARIANT=%d STUDENT_ID=%d SEED=%u READERS=%d WRITERS=%d RECORDS=%d "
                "OPS=%d TIMEOUT_MS=%d READ_MS=%d WRITE_MS=%d\n",
                VARIANT_ID, STUDENT_ID, (unsigned)cfg.seed, cfg.readers, cfg.writers,
                cfg.records, cfg.ops, cfg.timeoutMs, cfg.readMs, cfg.writeMs);
    for (int i = 0; i < total; ++i) {
        const Participant& p = parts[(size_t)i];
        double avg = p.attempts ? p.totalWaitMs / (double)p.attempts : 0.0;
        std::printf("P%d KIND=%s TID=%lu ATTEMPTS=%llu SUCCESS=%llu TIMEOUTS=%llu "
                    "AVG_WAIT_MS=%.3f MAX_WAIT_MS=%.3f\n",
                    p.id, p.writer ? "WRITER" : "READER", (unsigned long)p.tid,
                    p.attempts, p.successes, p.timeouts, avg, p.maxWaitMs);
    }
    std::printf("TOTAL ATTEMPTS=%llu SUCCESS=%llu READER_SUCCESS=%llu WRITER_SUCCESS=%llu "
                "TIMEOUTS=%llu READER_TIMEOUTS=%llu WRITER_TIMEOUTS=%llu\n",
                m.attempts, m.successes, m.readerSuccesses, m.writerSuccesses,
                m.timeouts, m.readerTimeouts, m.writerTimeouts);
    std::printf("AVG_WAIT_MS=%.3f AVG_WAIT_SUCCESS_MS=%.3f MAX_WAIT_MS=%.3f "
                "TOTAL_MS=%.3f THROUGHPUT_OPS_PER_SEC=%.3f MAX_CONCURRENT_ACCESS=%lld\n",
                m.avgWaitMs, m.avgWaitSuccessMs, m.maxWaitMs, m.totalMs,
                m.throughput, g_maxInside);
    std::printf("INVARIANTS CONSISTENCY=%lld MUTUAL_EXCLUSION=%lld ABANDONED=%lld "
                "RELEASE_FAILURES=%lld WAIT_FAILURES=%lld ACCOUNTING=%lld RESOURCES=%lld TOTAL=%lld\n",
                g_consistencyViolations, g_exclusionViolations, g_abandoned,
                g_releaseFailures, g_waitFailures, g_accountingViolations,
                g_resourceViolations, m.totalViolations);
    std::fflush(stdout);

    bool jsonOk = true;
    if (!cfg.jsonPath.empty()) jsonOk = writeJson(cfg.jsonPath.c_str(), parts, m);

    CloseHandle(g_mutex);
    DeleteCriticalSection(&g_logCs);

    if (!jsonOk) return 1;
    return m.totalViolations == 0 ? 0 : 2;
}
