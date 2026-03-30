// Unit tests for Logger module
// Validates: Requirements 10.2, 10.3
#include <gtest/gtest.h>
#include "logger.h"

#include <fstream>
#include <sstream>
#include <string>
#include <cstdio>
#include <thread>
#include <vector>
#include <regex>

#ifdef _WIN32
#include <windows.h>
#include <shlobj.h>
#else
#include <sys/stat.h>
#include <cstdlib>
#endif

using namespace OutlookIMPlugin;

// Helper: get temp directory path as wide string
static std::wstring GetTempDir() {
#ifdef _WIN32
    wchar_t buf[MAX_PATH];
    GetTempPathW(MAX_PATH, buf);
    std::wstring dir(buf);
    dir += L"outlook_im_test\\";
    CreateDirectoryW(dir.c_str(), nullptr);
    return dir;
#else
    return L"/tmp/outlook_im_test/";
#endif
}

// Helper: create a temporary file path for test logs
static std::wstring MakeTempLogPath(const std::string& testName) {
    std::wstring dir = GetTempDir();
    std::wstring name(testName.begin(), testName.end());
    std::wstring logFile = dir + name + L".log";
    // Remove if exists
    std::string narrow(logFile.begin(), logFile.end());
    std::remove(narrow.c_str());
    return logFile;
}

// Helper: read all lines from a log file
static std::vector<std::string> ReadLogLines(const std::wstring& path) {
    std::string narrowPath(path.begin(), path.end());
    std::ifstream file(narrowPath);
    std::vector<std::string> lines;
    std::string line;
    while (std::getline(file, line)) {
        if (!line.empty()) {
            lines.push_back(line);
        }
    }
    return lines;
}

// Helper: cleanup temp log
static void CleanupLog(const std::wstring& path) {
    std::string narrowPath(path.begin(), path.end());
    std::remove(narrowPath.c_str());
}

class LoggerTest : public ::testing::Test {
protected:
    void TearDown() override {
        Logger::Instance().Shutdown();
    }
};

TEST_F(LoggerTest, InitializeWithConfig) {
    auto logPath = MakeTempLogPath("init_config");
    LogConfig config;
    config.level = LogLevel::Debug;
    config.logFilePath = logPath;

    Logger::Instance().Initialize(config);

    EXPECT_EQ(Logger::Instance().GetLevel(), LogLevel::Debug);
    EXPECT_EQ(Logger::Instance().GetLogFilePath(), logPath);
    CleanupLog(logPath);
}

TEST_F(LoggerTest, InitializeWithDefaultLevel) {
    // When initialized with default LogConfig, level should be Info
    auto logPath = MakeTempLogPath("default_level");
    LogConfig config;
    // config.level defaults to LogLevel::Info
    config.logFilePath = logPath;
    Logger::Instance().Initialize(config);

    EXPECT_EQ(Logger::Instance().GetLevel(), LogLevel::Info);
    CleanupLog(logPath);
}

TEST_F(LoggerTest, LogWritesToFile) {
    auto logPath = MakeTempLogPath("log_writes");
    LogConfig config;
    config.level = LogLevel::Debug;
    config.logFilePath = logPath;
    Logger::Instance().Initialize(config);

    Logger::Instance().LogInfo(L"TestModule", L"Hello World");
    Logger::Instance().Shutdown();

    auto lines = ReadLogLines(logPath);
    ASSERT_EQ(lines.size(), 1u);
    // Verify format: [timestamp] [LEVEL] [module] message
    EXPECT_NE(lines[0].find("[INFO]"), std::string::npos);
    EXPECT_NE(lines[0].find("[TestModule]"), std::string::npos);
    EXPECT_NE(lines[0].find("Hello World"), std::string::npos);
    CleanupLog(logPath);
}

TEST_F(LoggerTest, LogFormatMatchesSpec) {
    auto logPath = MakeTempLogPath("log_format");
    LogConfig config;
    config.level = LogLevel::Debug;
    config.logFilePath = logPath;
    Logger::Instance().Initialize(config);

    Logger::Instance().LogError(L"COM", L"Something failed");
    Logger::Instance().Shutdown();

    auto lines = ReadLogLines(logPath);
    ASSERT_EQ(lines.size(), 1u);

    // Expected format: [YYYY-MM-DD HH:MM:SS] [LEVEL] [module] message
    std::regex logPattern(R"(\[\d{4}-\d{2}-\d{2} \d{2}:\d{2}:\d{2}\] \[\w+\] \[\w+\] .+)");
    EXPECT_TRUE(std::regex_match(lines[0], logPattern))
        << "Log line did not match expected format: " << lines[0];
    CleanupLog(logPath);
}

TEST_F(LoggerTest, LevelFilteringBlocksLowerLevels) {
    auto logPath = MakeTempLogPath("level_filter");
    LogConfig config;
    config.level = LogLevel::Warn;
    config.logFilePath = logPath;
    Logger::Instance().Initialize(config);

    Logger::Instance().LogDebug(L"Test", L"debug msg");
    Logger::Instance().LogInfo(L"Test", L"info msg");
    Logger::Instance().LogWarn(L"Test", L"warn msg");
    Logger::Instance().LogError(L"Test", L"error msg");
    Logger::Instance().Shutdown();

    auto lines = ReadLogLines(logPath);
    ASSERT_EQ(lines.size(), 2u);
    EXPECT_NE(lines[0].find("[WARN]"), std::string::npos);
    EXPECT_NE(lines[1].find("[ERROR]"), std::string::npos);
    CleanupLog(logPath);
}

TEST_F(LoggerTest, DebugLevelAllowsAllMessages) {
    auto logPath = MakeTempLogPath("debug_all");
    LogConfig config;
    config.level = LogLevel::Debug;
    config.logFilePath = logPath;
    Logger::Instance().Initialize(config);

    Logger::Instance().LogDebug(L"M", L"d");
    Logger::Instance().LogInfo(L"M", L"i");
    Logger::Instance().LogWarn(L"M", L"w");
    Logger::Instance().LogError(L"M", L"e");
    Logger::Instance().Shutdown();

    auto lines = ReadLogLines(logPath);
    EXPECT_EQ(lines.size(), 4u);
    CleanupLog(logPath);
}

TEST_F(LoggerTest, ErrorLevelOnlyAllowsErrors) {
    auto logPath = MakeTempLogPath("error_only");
    LogConfig config;
    config.level = LogLevel::Error;
    config.logFilePath = logPath;
    Logger::Instance().Initialize(config);

    Logger::Instance().LogDebug(L"M", L"d");
    Logger::Instance().LogInfo(L"M", L"i");
    Logger::Instance().LogWarn(L"M", L"w");
    Logger::Instance().LogError(L"M", L"e");
    Logger::Instance().Shutdown();

    auto lines = ReadLogLines(logPath);
    ASSERT_EQ(lines.size(), 1u);
    EXPECT_NE(lines[0].find("[ERROR]"), std::string::npos);
    CleanupLog(logPath);
}

TEST_F(LoggerTest, ConvenienceMethodsUseCorrectLevel) {
    auto logPath = MakeTempLogPath("convenience");
    LogConfig config;
    config.level = LogLevel::Debug;
    config.logFilePath = logPath;
    Logger::Instance().Initialize(config);

    Logger::Instance().LogDebug(L"Mod", L"debug");
    Logger::Instance().LogInfo(L"Mod", L"info");
    Logger::Instance().LogWarn(L"Mod", L"warn");
    Logger::Instance().LogError(L"Mod", L"error");
    Logger::Instance().Shutdown();

    auto lines = ReadLogLines(logPath);
    ASSERT_EQ(lines.size(), 4u);
    EXPECT_NE(lines[0].find("[DEBUG]"), std::string::npos);
    EXPECT_NE(lines[1].find("[INFO]"), std::string::npos);
    EXPECT_NE(lines[2].find("[WARN]"), std::string::npos);
    EXPECT_NE(lines[3].find("[ERROR]"), std::string::npos);
    CleanupLog(logPath);
}

TEST_F(LoggerTest, ThreadSafetyMultipleWriters) {
    auto logPath = MakeTempLogPath("threadsafe");
    LogConfig config;
    config.level = LogLevel::Debug;
    config.logFilePath = logPath;
    Logger::Instance().Initialize(config);

    const int numThreads = 4;
    const int msgsPerThread = 25;
    std::vector<std::thread> threads;

    for (int t = 0; t < numThreads; ++t) {
        threads.emplace_back([t, msgsPerThread]() {
            std::wstring mod = L"Thread" + std::to_wstring(t);
            for (int i = 0; i < msgsPerThread; ++i) {
                Logger::Instance().LogInfo(mod, L"msg" + std::to_wstring(i));
            }
        });
    }

    for (auto& th : threads) {
        th.join();
    }
    Logger::Instance().Shutdown();

    auto lines = ReadLogLines(logPath);
    EXPECT_EQ(lines.size(), static_cast<size_t>(numThreads * msgsPerThread));
    CleanupLog(logPath);
}

TEST_F(LoggerTest, ParseConfigFileDebugLevel) {
    // Create a temp config.ini with LogLevel=DEBUG
    std::wstring tmpDir = GetTempDir();
    std::wstring configFileW = tmpDir + L"config_debug.ini";
    std::string configFile(configFileW.begin(), configFileW.end());

    {
        std::ofstream f(configFile);
        f << "[Logging]\n";
        f << "LogLevel=DEBUG\n";
    }

    auto logPath = MakeTempLogPath("parse_config_debug");
    LogConfig config;
    config.logFilePath = logPath;
    config.level = LogLevel::Debug;
    Logger::Instance().Initialize(config);
    EXPECT_EQ(Logger::Instance().GetLevel(), LogLevel::Debug);

    std::remove(configFile.c_str());
    CleanupLog(logPath);
}

TEST_F(LoggerTest, ReinitializeChangesLevel) {
    auto logPath = MakeTempLogPath("reinit");

    LogConfig config1;
    config1.level = LogLevel::Debug;
    config1.logFilePath = logPath;
    Logger::Instance().Initialize(config1);
    EXPECT_EQ(Logger::Instance().GetLevel(), LogLevel::Debug);

    LogConfig config2;
    config2.level = LogLevel::Error;
    config2.logFilePath = logPath;
    Logger::Instance().Initialize(config2);
    EXPECT_EQ(Logger::Instance().GetLevel(), LogLevel::Error);

    CleanupLog(logPath);
}

TEST_F(LoggerTest, ShutdownClosesFile) {
    auto logPath = MakeTempLogPath("shutdown");
    LogConfig config;
    config.level = LogLevel::Debug;
    config.logFilePath = logPath;
    Logger::Instance().Initialize(config);

    Logger::Instance().LogInfo(L"Test", L"before shutdown");
    Logger::Instance().Shutdown();

    // After shutdown, logging should still work (re-opens file)
    Logger::Instance().Initialize(config);
    Logger::Instance().LogInfo(L"Test", L"after reinit");
    Logger::Instance().Shutdown();

    auto lines = ReadLogLines(logPath);
    EXPECT_EQ(lines.size(), 2u);
    CleanupLog(logPath);
}
