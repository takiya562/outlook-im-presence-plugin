// Feature: outlook-im-presence-plugin, Property 18: 日志级别过滤
// Validates: Requirements 10.2, 10.3
//
// Uses RapidCheck to generate random log level configurations and log messages,
// verifying that the level filtering logic is correct:
// - For any configured LogLevel L and any message LogLevel M:
//   if M >= L, the message should appear in the log file;
//   if M < L, it should NOT appear in the log file.

#include <gtest/gtest.h>
#include <rapidcheck.h>
#include <rapidcheck/gtest.h>

#include "logger.h"

#include <fstream>
#include <string>
#include <atomic>
#include <cstdio>

#ifdef _WIN32
#include <windows.h>
#endif

using namespace OutlookIMPlugin;

namespace {

// Atomic counter for unique temp file names across iterations
static std::atomic<int> g_fileCounter{0};

// Get temp directory
static std::wstring GetTempDir() {
#ifdef _WIN32
    wchar_t buf[MAX_PATH];
    GetTempPathW(MAX_PATH, buf);
    std::wstring dir(buf);
    dir += L"outlook_im_prop_test\\";
    CreateDirectoryW(dir.c_str(), nullptr);
    return dir;
#else
    return L"/tmp/outlook_im_prop_test/";
#endif
}

// Create a unique temp log file path for each test iteration
std::wstring MakeUniqueTempLogPath() {
    int id = g_fileCounter.fetch_add(1);
    std::wstring dir = GetTempDir();
    std::wstring logFile = dir + L"prop18_" + std::to_wstring(id) + L".log";
    std::string narrow(logFile.begin(), logFile.end());
    std::remove(narrow.c_str());
    return logFile;
}

// Read all content from a log file as a narrow string
std::string ReadFileContent(const std::wstring& path) {
    std::string narrowPath(path.begin(), path.end());
    std::ifstream file(narrowPath);
    std::string content((std::istreambuf_iterator<char>(file)),
                         std::istreambuf_iterator<char>());
    return content;
}

// Cleanup a temp log file
void CleanupTempLog(const std::wstring& path) {
    std::string narrowPath(path.begin(), path.end());
    std::remove(narrowPath.c_str());
}

// Map integer 0-3 to LogLevel enum
LogLevel IntToLogLevel(int v) {
    switch (v) {
        case 0: return LogLevel::Debug;
        case 1: return LogLevel::Info;
        case 2: return LogLevel::Warn;
        case 3: return LogLevel::Error;
        default: return LogLevel::Info;
    }
}

// Map LogLevel to a string marker we can search for in the log file
std::string LogLevelToMarker(LogLevel level) {
    switch (level) {
        case LogLevel::Debug: return "[DEBUG]";
        case LogLevel::Info:  return "[INFO]";
        case LogLevel::Warn:  return "[WARN]";
        case LogLevel::Error: return "[ERROR]";
        default:              return "[UNKNOWN]";
    }
}

} // anonymous namespace

// Property 18: For any configured LogLevel L and any message LogLevel M,
// the message appears in the log file if and only if M >= L.
RC_GTEST_PROP(LogLevelFiltering,
              MessageAppearsIffLevelSufficient,
              ()) {
    // Generate random config level (0=Debug .. 3=Error)
    int configLevelInt = *rc::gen::inRange(0, 4);
    // Generate random message level (0=Debug .. 3=Error)
    int msgLevelInt = *rc::gen::inRange(0, 4);

    LogLevel configLevel = IntToLogLevel(configLevelInt);
    LogLevel msgLevel = IntToLogLevel(msgLevelInt);

    // Set up logger with unique temp file
    auto logPath = MakeUniqueTempLogPath();
    LogConfig config;
    config.level = configLevel;
    config.logFilePath = logPath;

    Logger::Instance().Initialize(config);
    Logger::Instance().Log(msgLevel, L"PropTest", L"test_message_marker");
    Logger::Instance().Shutdown();

    // Read the file and check for the message
    std::string content = ReadFileContent(logPath);
    bool messagePresent = content.find("test_message_marker") != std::string::npos;

    bool shouldBePresent = (msgLevelInt >= configLevelInt);

    RC_ASSERT(messagePresent == shouldBePresent);

    CleanupTempLog(logPath);
}

// Property 18b: When message level >= config level, the correct level marker
// appears in the log output.
RC_GTEST_PROP(LogLevelFiltering,
              WrittenMessageContainsCorrectLevelMarker,
              ()) {
    int configLevelInt = *rc::gen::inRange(0, 4);
    // Generate message level that is >= config level (guaranteed to be written)
    int msgLevelInt = *rc::gen::inRange(configLevelInt, 4);

    LogLevel configLevel = IntToLogLevel(configLevelInt);
    LogLevel msgLevel = IntToLogLevel(msgLevelInt);

    auto logPath = MakeUniqueTempLogPath();
    LogConfig config;
    config.level = configLevel;
    config.logFilePath = logPath;

    Logger::Instance().Initialize(config);
    Logger::Instance().Log(msgLevel, L"MarkerTest", L"check_marker");
    Logger::Instance().Shutdown();

    std::string content = ReadFileContent(logPath);
    std::string expectedMarker = LogLevelToMarker(msgLevel);

    // Message should be present
    RC_ASSERT(content.find("check_marker") != std::string::npos);
    // Correct level marker should be present
    RC_ASSERT(content.find(expectedMarker) != std::string::npos);

    CleanupTempLog(logPath);
}

// Property 18c: Multiple messages at different levels — only those at or above
// the configured level appear in the log file.
RC_GTEST_PROP(LogLevelFiltering,
              MultipleMessagesFilteredCorrectly,
              ()) {
    int configLevelInt = *rc::gen::inRange(0, 4);
    LogLevel configLevel = IntToLogLevel(configLevelInt);

    auto logPath = MakeUniqueTempLogPath();
    LogConfig config;
    config.level = configLevel;
    config.logFilePath = logPath;

    Logger::Instance().Initialize(config);

    // Log one message at each level with a unique tag
    for (int lvl = 0; lvl < 4; ++lvl) {
        std::wstring tag = L"msg_level_" + std::to_wstring(lvl);
        Logger::Instance().Log(IntToLogLevel(lvl), L"MultiTest", tag);
    }
    Logger::Instance().Shutdown();

    std::string content = ReadFileContent(logPath);

    for (int lvl = 0; lvl < 4; ++lvl) {
        std::string tag = "msg_level_" + std::to_string(lvl);
        bool found = content.find(tag) != std::string::npos;
        bool shouldBeFound = (lvl >= configLevelInt);
        RC_ASSERT(found == shouldBeFound);
    }

    CleanupTempLog(logPath);
}
