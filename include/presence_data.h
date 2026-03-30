#pragma once
// Core data structures for the Outlook IM Presence Plugin.

#include "uc_collaboration_lib.h"
#include <string>
#include <vector>
#include <unordered_map>

namespace OutlookIMPlugin {

using UCCollaborationLib::ContactAvailability;
using UCCollaborationLib::ContactActivity;
using UCCollaborationLib::ClientState;

// Presence data for a single contact
struct PresenceData {
    ContactAvailability availability = ContactAvailability::Offline;
    ContactActivity activity = ContactActivity::Offline;
    std::wstring displayName;
    std::wstring statusText;
    std::wstring photoUrl;
    FILETIME lastUpdated = {0, 0};
};

// Contact group data from IM client
struct GroupData {
    std::wstring name;
    std::vector<std::wstring> memberUris;
};

// Log severity levels
enum class LogLevel {
    Debug = 0,
    Info = 1,
    Warn = 2,
    Error = 3
};

// Log configuration
struct LogConfig {
    LogLevel level = LogLevel::Info;
    std::wstring logFilePath;
};

// Locale-specific text mappings for availability and activity descriptions
struct LocaleTextMap {
    LCID localeId = 0;
    std::unordered_map<ContactAvailability, std::wstring> availabilityTexts;
    std::unordered_map<ContactActivity, std::wstring> activityTexts;
};

} // namespace OutlookIMPlugin
