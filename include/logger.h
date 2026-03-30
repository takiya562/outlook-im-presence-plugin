#pragma once
// Logger — singleton logging module for the Outlook IM Presence Plugin.
// Supports DEBUG/INFO/WARN/ERROR levels, config.ini-based configuration,
// and thread-safe file output.

#include "presence_data.h"
#include <mutex>
#include <fstream>
#include <string>

namespace OutlookIMPlugin {

class Logger {
public:
    // Singleton access
    static Logger& Instance();

    // Initialize with explicit config (log level + optional file path)
    void Initialize(const LogConfig& config);

    // Initialize by reading config.ini from default location
    void InitializeFromConfigFile();

    // Core log method
    void Log(LogLevel level, const std::wstring& module, const std::wstring& message);

    // Convenience methods
    void LogDebug(const std::wstring& module, const std::wstring& message);
    void LogInfo(const std::wstring& module, const std::wstring& message);
    void LogWarn(const std::wstring& module, const std::wstring& message);
    void LogError(const std::wstring& module, const std::wstring& message);

    // Accessors (for testing)
    LogLevel GetLevel() const;
    std::wstring GetLogFilePath() const;

    // Shutdown and flush
    void Shutdown();

    // Non-copyable
    Logger(const Logger&) = delete;
    Logger& operator=(const Logger&) = delete;

private:
    Logger() = default;
    ~Logger();

    // Resolve default log file path: %APPDATA%\OutlookIMPresencePlugin\logs\plugin.log
    static std::wstring GetDefaultLogFilePath();

    // Resolve default config.ini path: %APPDATA%\OutlookIMPresencePlugin\config.ini
    static std::wstring GetDefaultConfigFilePath();

    // Parse config.ini to extract log level
    LogLevel ParseConfigFile(const std::wstring& configPath);

    // Ensure parent directories exist for the log file
    static void EnsureDirectoryExists(const std::wstring& filePath);

    // Convert LogLevel to string label
    static std::wstring LevelToString(LogLevel level);

    // Get current timestamp as formatted string
    static std::wstring GetTimestamp();

    // Open the log file stream if not already open
    void EnsureFileOpen();

    std::mutex mutex_;
    LogLevel level_ = LogLevel::Info;
    std::wstring logFilePath_;
    std::wofstream fileStream_;
    bool initialized_ = false;
};

} // namespace OutlookIMPlugin
