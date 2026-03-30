#pragma once
// Static locale text data for availability and activity descriptions.
// Provides Chinese (Simplified, LCID=2052) and English (LCID=1033) mappings.
// Validates: Requirements 9.1, 9.2, 9.3

#include "presence_data.h"

namespace OutlookIMPlugin {

// Default English LCID
constexpr LCID LCID_ENGLISH = 1033;
// Chinese Simplified LCID
constexpr LCID LCID_CHINESE_SIMPLIFIED = 2052;

// Get the system locale ID. On Windows, wraps GetUserDefaultLCID().
// On non-Windows platforms, returns LCID_ENGLISH (1033).
inline LCID GetSystemLocaleId() {
#ifdef _WIN32
    return ::GetUserDefaultLCID();
#else
    return LCID_ENGLISH;
#endif
}

// Build and return the English (1033) locale text map.
inline LocaleTextMap GetEnglishLocaleTextMap() {
    LocaleTextMap map;
    map.localeId = LCID_ENGLISH;

    map.availabilityTexts[ContactAvailability::Free]            = L"Available";
    map.availabilityTexts[ContactAvailability::FreeIdle]        = L"Available (Idle)";
    map.availabilityTexts[ContactAvailability::Busy]            = L"Busy";
    map.availabilityTexts[ContactAvailability::BusyIdle]        = L"Busy (Idle)";
    map.availabilityTexts[ContactAvailability::DoNotDisturb]    = L"Do Not Disturb";
    map.availabilityTexts[ContactAvailability::TemporarilyAway] = L"Temporarily Away";
    map.availabilityTexts[ContactAvailability::Away]            = L"Away";
    map.availabilityTexts[ContactAvailability::Offline]         = L"Offline";

    map.activityTexts[ContactActivity::Available]   = L"Available";
    map.activityTexts[ContactActivity::InACall]     = L"In a Call";
    map.activityTexts[ContactActivity::InAMeeting]  = L"In a Meeting";
    map.activityTexts[ContactActivity::OutOfOffice] = L"Out of Office";
    map.activityTexts[ContactActivity::Presenting]  = L"Presenting";
    map.activityTexts[ContactActivity::Away]        = L"Away";
    map.activityTexts[ContactActivity::Offline]     = L"Offline";

    return map;
}

// Build and return the Chinese Simplified (2052) locale text map.
inline LocaleTextMap GetChineseLocaleTextMap() {
    LocaleTextMap map;
    map.localeId = LCID_CHINESE_SIMPLIFIED;

    map.availabilityTexts[ContactAvailability::Free]            = L"有空";
    map.availabilityTexts[ContactAvailability::FreeIdle]        = L"有空（空闲）";
    map.availabilityTexts[ContactAvailability::Busy]            = L"忙碌";
    map.availabilityTexts[ContactAvailability::BusyIdle]        = L"忙碌（空闲）";
    map.availabilityTexts[ContactAvailability::DoNotDisturb]    = L"请勿打扰";
    map.availabilityTexts[ContactAvailability::TemporarilyAway] = L"暂时离开";
    map.availabilityTexts[ContactAvailability::Away]            = L"离开";
    map.availabilityTexts[ContactAvailability::Offline]         = L"离线";

    map.activityTexts[ContactActivity::Available]   = L"有空";
    map.activityTexts[ContactActivity::InACall]     = L"通话中";
    map.activityTexts[ContactActivity::InAMeeting]  = L"会议中";
    map.activityTexts[ContactActivity::OutOfOffice] = L"外出";
    map.activityTexts[ContactActivity::Presenting]  = L"演示中";
    map.activityTexts[ContactActivity::Away]        = L"离开";
    map.activityTexts[ContactActivity::Offline]     = L"离线";

    return map;
}

// Get the LocaleTextMap for a given LCID.
// Returns Chinese map for 2052, English map for 1033 or any unsupported LCID.
inline const LocaleTextMap& GetLocaleTextMap(LCID lcid) {
    static const LocaleTextMap english = GetEnglishLocaleTextMap();
    static const LocaleTextMap chinese = GetChineseLocaleTextMap();

    if (lcid == LCID_CHINESE_SIMPLIFIED) {
        return chinese;
    }
    return english; // default fallback
}

// Get availability description text for a given LCID and ContactAvailability.
// Returns empty string if the availability value is not found.
inline std::wstring GetAvailabilityText(LCID lcid, ContactAvailability availability) {
    const auto& map = GetLocaleTextMap(lcid);
    auto it = map.availabilityTexts.find(availability);
    if (it != map.availabilityTexts.end()) {
        return it->second;
    }
    return std::wstring();
}

// Get activity description text for a given LCID and ContactActivity.
// Returns empty string if the activity value is not found.
inline std::wstring GetActivityText(LCID lcid, ContactActivity activity) {
    const auto& map = GetLocaleTextMap(lcid);
    auto it = map.activityTexts.find(activity);
    if (it != map.activityTexts.end()) {
        return it->second;
    }
    return std::wstring();
}

} // namespace OutlookIMPlugin
