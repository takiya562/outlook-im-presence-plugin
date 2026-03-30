// Feature: outlook-im-presence-plugin, Property 16: 本地化文本正确性
// Validates: Requirements 9.2
//
// Uses RapidCheck to verify that for any supported LCID and any
// ContactAvailability/ContactActivity value, the locale data functions
// return non-empty strings, and that English and Chinese texts differ.

#include <gtest/gtest.h>
#include <rapidcheck.h>
#include <rapidcheck/gtest.h>

#include "locale_data.h"

using namespace OutlookIMPlugin;
using namespace UCCollaborationLib;

// ── Property 16a: GetAvailabilityText returns non-empty for any supported
//    LCID and any valid ContactAvailability value.
RC_GTEST_PROP(LocaleTextCorrectness,
              AvailabilityTextNonEmptyForAnySupportedLcid,
              ()) {
    auto lcid = *rc::gen::element(LCID_ENGLISH, LCID_CHINESE_SIMPLIFIED);
    auto availability = *rc::gen::element(
        ContactAvailability::Free,
        ContactAvailability::FreeIdle,
        ContactAvailability::Busy,
        ContactAvailability::BusyIdle,
        ContactAvailability::DoNotDisturb,
        ContactAvailability::TemporarilyAway,
        ContactAvailability::Away,
        ContactAvailability::Offline);

    auto text = GetAvailabilityText(lcid, availability);
    RC_ASSERT(!text.empty());
}

// ── Property 16b: GetActivityText returns non-empty for any supported
//    LCID and any valid ContactActivity value.
RC_GTEST_PROP(LocaleTextCorrectness,
              ActivityTextNonEmptyForAnySupportedLcid,
              ()) {
    auto lcid = *rc::gen::element(LCID_ENGLISH, LCID_CHINESE_SIMPLIFIED);
    auto activity = *rc::gen::element(
        ContactActivity::Available,
        ContactActivity::InACall,
        ContactActivity::InAMeeting,
        ContactActivity::OutOfOffice,
        ContactActivity::Presenting,
        ContactActivity::Away,
        ContactActivity::Offline);

    auto text = GetActivityText(lcid, activity);
    RC_ASSERT(!text.empty());
}

// ── Property 16c: For any ContactAvailability value, English and Chinese
//    texts are different.
RC_GTEST_PROP(LocaleTextCorrectness,
              AvailabilityTextDiffersBetweenLocales,
              ()) {
    auto availability = *rc::gen::element(
        ContactAvailability::Free,
        ContactAvailability::FreeIdle,
        ContactAvailability::Busy,
        ContactAvailability::BusyIdle,
        ContactAvailability::DoNotDisturb,
        ContactAvailability::TemporarilyAway,
        ContactAvailability::Away,
        ContactAvailability::Offline);

    auto enText = GetAvailabilityText(LCID_ENGLISH, availability);
    auto cnText = GetAvailabilityText(LCID_CHINESE_SIMPLIFIED, availability);
    RC_ASSERT(enText != cnText);
}

// ── Property 16d: For any ContactActivity value, English and Chinese
//    texts are different.
RC_GTEST_PROP(LocaleTextCorrectness,
              ActivityTextDiffersBetweenLocales,
              ()) {
    auto activity = *rc::gen::element(
        ContactActivity::Available,
        ContactActivity::InACall,
        ContactActivity::InAMeeting,
        ContactActivity::OutOfOffice,
        ContactActivity::Presenting,
        ContactActivity::Away,
        ContactActivity::Offline);

    auto enText = GetActivityText(LCID_ENGLISH, activity);
    auto cnText = GetActivityText(LCID_CHINESE_SIMPLIFIED, activity);
    RC_ASSERT(enText != cnText);
}
