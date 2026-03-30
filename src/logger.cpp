#include "logger.h"

#include <chrono>
#include <ctime>
#include <iomanip>
#include <sstream>
#include <fstream>
#include <algorithm>
#include <locale>

#ifdef _WIN32
#include <windows.h>
#include <shlobj.h>
#else
#include <cstdlib>
#include <sys/stat.h>
#endif

namespace OutlookIMPlugin {

Logger& Logger::Instance() {
    static Logger instance;
    return instance;
}

Logger::~Logger() {
    Shutdown();
}

void Logger::Initialize(const LogConfig& config) {
    std::lock_guard<std::mutex> lock(mutex_);
    level_ = config.level;
    logFilePath_ = config.logFilePath.empty() ? GetDefaultLogFilePath() : config.logFilePath;
    if (fileStream_.is_open()) {
        fileStream_.close();
    }
    initialized_ = true;
}

void Logger::InitializeFromConfigFile() {
    std::wstring configPath = GetDefaultConfigFilePath();
    LogLevel parsedLevel = ParseConfigFile(configPath);

    LogConfig config;
    config.level = parsedLevel;
    config.logFilePath = GetDefaultLogFilePath();
    Initialize(config);
}

void Logger::Log(LogLevel level, const std::wstring& module, const std::wstring& message) {
    std::lock_guard<std::mutex> lock(mutex_);

    if (static_cast<int>(level) < static_cast<int>(level_)) {
        return;
    }

    EnsureFileOpen();
    if (!fileStream_.is_open()) {
        return;
    }

    std::wstring timestamp = GetTimestamp();
    std::wstring levelStr = LevelToString(level);

    fileStream_ << L"[" << timestamp << L"] ["
                << levelStr << L"] ["
                << module << L"] "
                << message << L"\n";
    fileStream_.flush();
}

void Logger::LogDebug(const std::wstring& module, const std::wstring& message) {
    Log(LogLevel::Debug, module, message);
}

void Logger::LogInfo(const std::wstring& module, const std::wstring& message) {
    Log(LogLevel::Info, module, message);
}

void Logger::LogWarn(const std::wstring& module, const std::wstring& message) {
    Log(LogLevel::Warn, module, message);
}

void Logger::LogError(const std::wstring& module, const std::wstring& message) {
    Log(LogLevel::Error, module, message);
}

LogLevel Logger::GetLevel() const {
    return level_;
}

std::wstring Logger::GetLogFilePath() const {
    return logFilePath_;
}

void Logger::Shutdown() {
    std::lock_guard<std::mutex> lock(mutex_);
    if (fileStream_.is_open()) {
        fileStream_.flush();
        fileStream_.close();
    }
    initialized_ = false;
}

std::wstring Logger::GetDefaultLogFilePath() {
#ifdef _WIN32
    wchar_t appDataPath[MAX_PATH] = {0};
    if (SUCCEEDED(SHGetFolderPathW(nullptr, CSIDL_APPDATA, nullptr, 0, appDataPath))) {
        std::wstring path(appDataPath);
        path += L"\\OutlookIMPresencePlugin\\logs\\plugin.log";
        return path;
    }
    return L"plugin.log";
#else
    const char* home = std::getenv("HOME");
    if (home) {
        std::string homePath(home);
        std::wstring wpath(homePath.begin(), homePath.end());
        wpath += L"/.OutlookIMPresencePlugin/logs/plugin.log";
        return wpath;
    }
    return L"plugin.log";
#endif
}

std::wstring Logger::GetDefaultConfigFilePath() {
#ifdef _WIN32
    wchar_t appDataPath[MAX_PATH] = {0};
    if (SUCCEEDED(SHGetFolderPathW(nullptr, CSIDL_APPDATA, nullptr, 0, appDataPath))) {
        std::wstring path(appDataPath);
        path += L"\\OutlookIMPresencePlugin\\config.ini";
        return path;
    }
    return L"config.ini";
#else
    const char* home = std::getenv("HOME");
    if (home) {
        std::string homePath(home);
        std::wstring wpath(homePath.begin(), homePath.end());
        wpath += L"/.OutlookIMPresencePlugin/config.ini";
        return wpath;
    }
    return L"config.ini";
#endif
}

LogLevel Logger::ParseConfigFile(const std::wstring& configPath) {
    LogLevel result = LogLevel::Info;

    std::string narrowPath(configPath.begin(), configPath.end());
    std::ifstream file(narrowPath);
    if (!file.is_open()) {
        return result;
    }

    std::string line;
    while (std::getline(file, line)) {
        size_t start = line.find_first_not_of(" \t\r\n");
        if (start == std::string::npos) continue;
        line = line.substr(start);

        if (line.empty() || line[0] == ';' || line[0] == '#' || line[0] == '[') {
            continue;
        }

        size_t eq = line.find('=');
        if (eq == std::string::npos) continue;

        std::string key = line.substr(0, eq);
        std::string value = line.substr(eq + 1);

        auto trim = [](std::string& s) {
            size_t b = s.find_first_not_of(" \t\r\n");
            size_t e = s.find_last_not_of(" \t\r\n");
            if (b == std::string::npos) { s.clear(); return; }
            s = s.substr(b, e - b + 1);
        };
        trim(key);
        trim(value);

        std::string lowerKey = key;
        std::transform(lowerKey.begin(), lowerKey.end(), lowerKey.begin(),
                       [](unsigned char c) { return static_cast<char>(std::tolower(c)); });

        if (lowerKey == "loglevel") {
            std::string lowerValue = value;
            std::transform(lowerValue.begin(), lowerValue.end(), lowerValue.begin(),
                           [](unsigned char c) { return static_cast<char>(std::tolower(c)); });

            if (lowerValue == "debug") result = LogLevel::Debug;
            else if (lowerValue == "info") result = LogLevel::Info;
            else if (lowerValue == "warn") result = LogLevel::Warn;
            else if (lowerValue == "error") result = LogLevel::Error;
            break;
        }
    }

    return result;
}

void Logger::EnsureDirectoryExists(const std::wstring& filePath) {
    size_t pos = filePath.find_last_of(L"/\\");
    if (pos == std::wstring::npos) return;

    std::wstring dirPath = filePath.substr(0, pos);

#ifdef _WIN32
    SHCreateDirectoryExW(nullptr, dirPath.c_str(), nullptr);
#else
    std::string narrowDir(dirPath.begin(), dirPath.end());
    std::string current;
    for (char c : narrowDir) {
        current += c;
        if (c == '/') {
            mkdir(current.c_str(), 0755);
        }
    }
    mkdir(narrowDir.c_str(), 0755);
#endif
}

std::wstring Logger::LevelToString(LogLevel level) {
    switch (level) {
        case LogLevel::Debug: return L"DEBUG";
        case LogLevel::Info:  return L"INFO";
        case LogLevel::Warn:  return L"WARN";
        case LogLevel::Error: return L"ERROR";
        default:              return L"UNKNOWN";
    }
}

std::wstring Logger::GetTimestamp() {
    auto now = std::chrono::system_clock::now();
    auto time_t_now = std::chrono::system_clock::to_time_t(now);

    std::tm tm_buf;
#ifdef _WIN32
    localtime_s(&tm_buf, &time_t_now);
#else
    localtime_r(&time_t_now, &tm_buf);
#endif

    std::wostringstream oss;
    oss << std::setfill(L'0')
        << (tm_buf.tm_year + 1900) << L"-"
        << std::setw(2) << (tm_buf.tm_mon + 1) << L"-"
        << std::setw(2) << tm_buf.tm_mday << L" "
        << std::setw(2) << tm_buf.tm_hour << L":"
        << std::setw(2) << tm_buf.tm_min << L":"
        << std::setw(2) << tm_buf.tm_sec;
    return oss.str();
}

void Logger::EnsureFileOpen() {
    if (fileStream_.is_open()) return;

    if (logFilePath_.empty()) {
        logFilePath_ = GetDefaultLogFilePath();
    }

    EnsureDirectoryExists(logFilePath_);

    std::string narrowPath(logFilePath_.begin(), logFilePath_.end());
    fileStream_.open(narrowPath, std::ios::app);
}

} // namespace OutlookIMPlugin
