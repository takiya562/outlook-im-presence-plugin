// Unit tests for CLocaleString and locale data mappings.
// Validates: Requirements 9.1, 9.2, 9.3
#include <gtest/gtest.h>
#include "locale_string.h"
#include "locale_data.h"

using namespace OutlookIMPlugin;
using namespace UCCollaborationLib;

// Helper to free BSTR allocated by CLocaleString on non-Windows
static void FreeBSTR(BSTR bstr) {
#ifdef _WIN32
    ::SysFreeString(bstr);
#else
    delete[] bstr;
#endif
}

// ── CLocaleString IUnknown tests ──────────────────────────────────────────

TEST(CLocaleString, QueryInterfaceIUnknown) {
    auto* ls = new CLocaleString(L"Test", 1033);
    IUnknown* unk = nullptr;
    HRESULT hr = ls->QueryInterface(IID_IUnknown, reinterpret_cast<void**>(&unk));
    EXPECT_EQ(hr, S_OK);
    EXPECT_NE(unk, nullptr);
    if (unk) unk->Release();
    ls->Release();
}

TEST(CLocaleString, QueryInterfaceILocaleString) {
    auto* ls = new CLocaleString(L"Test", 1033);
    UCCollaborationLib::ILocaleString* iface = nullptr;
    HRESULT hr = ls->QueryInterface(UCCollaborationLib::IID_ILocaleString,
                                     reinterpret_cast<void**>(&iface));
    EXPECT_EQ(hr, S_OK);
    EXPECT_NE(iface, nullptr);
    if (iface) iface->Release();
    ls->Release();
}

TEST(CLocaleString, QueryInterfaceUnsupported) {
    auto* ls = new CLocaleString(L"Test", 1033);
    void* ptr = nullptr;
    // Use IID_ILyncClient as an unsupported interface
    HRESULT hr = ls->QueryInterface(UCCollaborationLib::IID_ILyncClient, &ptr);
    EXPECT_EQ(hr, E_NOINTERFACE);
    EXPECT_EQ(ptr, nullptr);
    ls->Release();
}

TEST(CLocaleString, QueryInterfaceNullPointer) {
    auto* ls = new CLocaleString(L"Test", 1033);
    HRESULT hr = ls->QueryInterface(IID_IUnknown, nullptr);
    EXPECT_EQ(hr, E_INVALIDARG);
    ls->Release();
}

TEST(CLocaleString, AddRefRelease) {
    auto* ls = new CLocaleString(L"Test", 1033);
    // Initial refcount is 1
    ULONG ref = ls->AddRef(); // now 2
    EXPECT_EQ(ref, 2u);
    ref = ls->AddRef(); // now 3
    EXPECT_EQ(ref, 3u);
    ref = ls->Release(); // now 2
    EXPECT_EQ(ref, 2u);
    ls->Release(); // now 1
    ls->Release(); // now 0 → deleted
}

// ── CLocaleString get_Value / get_LocaleId tests ─────────────────────────

TEST(CLocaleString, GetValueEnglish) {
    auto* ls = new CLocaleString(L"Available", 1033);
    BSTR val = nullptr;
    HRESULT hr = ls->get_Value(&val);
    EXPECT_EQ(hr, S_OK);
    EXPECT_NE(val, nullptr);
    EXPECT_STREQ(val, L"Available");
    FreeBSTR(val);
    ls->Release();
}

TEST(CLocaleString, GetValueChinese) {
    auto* ls = new CLocaleString(L"有空", 2052);
    BSTR val = nullptr;
    HRESULT hr = ls->get_Value(&val);
    EXPECT_EQ(hr, S_OK);
    EXPECT_NE(val, nullptr);
    EXPECT_STREQ(val, L"有空");
    FreeBSTR(val);
    ls->Release();
}

TEST(CLocaleString, GetValueEmpty) {
    auto* ls = new CLocaleString(L"", 1033);
    BSTR val = nullptr;
    HRESULT hr = ls->get_Value(&val);
    EXPECT_EQ(hr, S_OK);
    FreeBSTR(val);
    ls->Release();
}

TEST(CLocaleString, GetValueNullPointer) {
    auto* ls = new CLocaleString(L"Test", 1033);
    HRESULT hr = ls->get_Value(nullptr);
    EXPECT_EQ(hr, E_INVALIDARG);
    ls->Release();
}

TEST(CLocaleString, GetLocaleId) {
    auto* ls = new CLocaleString(L"Test", 2052);
    LCID lcid = 0;
    HRESULT hr = ls->get_LocaleId(&lcid);
    EXPECT_EQ(hr, S_OK);
    EXPECT_EQ(lcid, 2052u);
    ls->Release();
}

TEST(CLocaleString, GetLocaleIdNullPointer) {
    auto* ls = new CLocaleString(L"Test", 1033);
    HRESULT hr = ls->get_LocaleId(nullptr);
    EXPECT_EQ(hr, E_INVALIDARG);
    ls->Release();
}

// ── Locale data tests ─────────────────────────────────────────────────────

TEST(LocaleData, EnglishAvailabilityTextsComplete) {
    const auto& map = GetLocaleTextMap(LCID_ENGLISH);
    EXPECT_EQ(map.localeId, LCID_ENGLISH);
    EXPECT_EQ(map.availabilityTexts.size(), 8u);
    EXPECT_EQ(map.availabilityTexts.at(ContactAvailability::Free), L"Available");
    EXPECT_EQ(map.availabilityTexts.at(ContactAvailability::FreeIdle), L"Available (Idle)");
    EXPECT_EQ(map.availabilityTexts.at(ContactAvailability::Busy), L"Busy");
    EXPECT_EQ(map.availabilityTexts.at(ContactAvailability::BusyIdle), L"Busy (Idle)");
    EXPECT_EQ(map.availabilityTexts.at(ContactAvailability::DoNotDisturb), L"Do Not Disturb");
    EXPECT_EQ(map.availabilityTexts.at(ContactAvailability::TemporarilyAway), L"Temporarily Away");
    EXPECT_EQ(map.availabilityTexts.at(ContactAvailability::Away), L"Away");
    EXPECT_EQ(map.availabilityTexts.at(ContactAvailability::Offline), L"Offline");
}

TEST(LocaleData, EnglishActivityTextsComplete) {
    const auto& map = GetLocaleTextMap(LCID_ENGLISH);
    EXPECT_EQ(map.activityTexts.size(), 7u);
    EXPECT_EQ(map.activityTexts.at(ContactActivity::Available), L"Available");
    EXPECT_EQ(map.activityTexts.at(ContactActivity::InACall), L"In a Call");
    EXPECT_EQ(map.activityTexts.at(ContactActivity::InAMeeting), L"In a Meeting");
    EXPECT_EQ(map.activityTexts.at(ContactActivity::OutOfOffice), L"Out of Office");
    EXPECT_EQ(map.activityTexts.at(ContactActivity::Presenting), L"Presenting");
    EXPECT_EQ(map.activityTexts.at(ContactActivity::Away), L"Away");
    EXPECT_EQ(map.activityTexts.at(ContactActivity::Offline), L"Offline");
}

TEST(LocaleData, ChineseAvailabilityTextsComplete) {
    const auto& map = GetLocaleTextMap(LCID_CHINESE_SIMPLIFIED);
    EXPECT_EQ(map.localeId, LCID_CHINESE_SIMPLIFIED);
    EXPECT_EQ(map.availabilityTexts.size(), 8u);
    EXPECT_EQ(map.availabilityTexts.at(ContactAvailability::Free), L"有空");
    EXPECT_EQ(map.availabilityTexts.at(ContactAvailability::FreeIdle), L"有空（空闲）");
    EXPECT_EQ(map.availabilityTexts.at(ContactAvailability::Busy), L"忙碌");
    EXPECT_EQ(map.availabilityTexts.at(ContactAvailability::BusyIdle), L"忙碌（空闲）");
    EXPECT_EQ(map.availabilityTexts.at(ContactAvailability::DoNotDisturb), L"请勿打扰");
    EXPECT_EQ(map.availabilityTexts.at(ContactAvailability::TemporarilyAway), L"暂时离开");
    EXPECT_EQ(map.availabilityTexts.at(ContactAvailability::Away), L"离开");
    EXPECT_EQ(map.availabilityTexts.at(ContactAvailability::Offline), L"离线");
}

TEST(LocaleData, ChineseActivityTextsComplete) {
    const auto& map = GetLocaleTextMap(LCID_CHINESE_SIMPLIFIED);
    EXPECT_EQ(map.activityTexts.size(), 7u);
    EXPECT_EQ(map.activityTexts.at(ContactActivity::Available), L"有空");
    EXPECT_EQ(map.activityTexts.at(ContactActivity::InACall), L"通话中");
    EXPECT_EQ(map.activityTexts.at(ContactActivity::InAMeeting), L"会议中");
    EXPECT_EQ(map.activityTexts.at(ContactActivity::OutOfOffice), L"外出");
    EXPECT_EQ(map.activityTexts.at(ContactActivity::Presenting), L"演示中");
    EXPECT_EQ(map.activityTexts.at(ContactActivity::Away), L"离开");
    EXPECT_EQ(map.activityTexts.at(ContactActivity::Offline), L"离线");
}

TEST(LocaleData, UnsupportedLcidFallsBackToEnglish) {
    // French LCID = 1036, should fall back to English
    const auto& map = GetLocaleTextMap(1036);
    EXPECT_EQ(map.localeId, LCID_ENGLISH);
    EXPECT_EQ(map.availabilityTexts.at(ContactAvailability::Free), L"Available");
}

TEST(LocaleData, GetAvailabilityTextEnglish) {
    EXPECT_EQ(GetAvailabilityText(LCID_ENGLISH, ContactAvailability::Free), L"Available");
    EXPECT_EQ(GetAvailabilityText(LCID_ENGLISH, ContactAvailability::Busy), L"Busy");
    EXPECT_EQ(GetAvailabilityText(LCID_ENGLISH, ContactAvailability::Offline), L"Offline");
}

TEST(LocaleData, GetAvailabilityTextChinese) {
    EXPECT_EQ(GetAvailabilityText(LCID_CHINESE_SIMPLIFIED, ContactAvailability::Free), L"有空");
    EXPECT_EQ(GetAvailabilityText(LCID_CHINESE_SIMPLIFIED, ContactAvailability::Busy), L"忙碌");
    EXPECT_EQ(GetAvailabilityText(LCID_CHINESE_SIMPLIFIED, ContactAvailability::Offline), L"离线");
}

TEST(LocaleData, GetActivityTextEnglish) {
    EXPECT_EQ(GetActivityText(LCID_ENGLISH, ContactActivity::Available), L"Available");
    EXPECT_EQ(GetActivityText(LCID_ENGLISH, ContactActivity::InACall), L"In a Call");
    EXPECT_EQ(GetActivityText(LCID_ENGLISH, ContactActivity::Offline), L"Offline");
}

TEST(LocaleData, GetActivityTextChinese) {
    EXPECT_EQ(GetActivityText(LCID_CHINESE_SIMPLIFIED, ContactActivity::Available), L"有空");
    EXPECT_EQ(GetActivityText(LCID_CHINESE_SIMPLIFIED, ContactActivity::InACall), L"通话中");
    EXPECT_EQ(GetActivityText(LCID_CHINESE_SIMPLIFIED, ContactActivity::Offline), L"离线");
}

TEST(LocaleData, GetSystemLocaleIdReturnsEnglishOnNonWindows) {
    // On non-Windows test builds, this should return 1033
#ifndef _WIN32
    EXPECT_EQ(GetSystemLocaleId(), LCID_ENGLISH);
#else
    // On Windows, just verify it returns a non-zero value
    EXPECT_NE(GetSystemLocaleId(), 0u);
#endif
}

TEST(LocaleData, DifferentLocalesReturnDifferentTexts) {
    // English and Chinese texts for the same availability should differ
    auto enText = GetAvailabilityText(LCID_ENGLISH, ContactAvailability::Free);
    auto cnText = GetAvailabilityText(LCID_CHINESE_SIMPLIFIED, ContactAvailability::Free);
    EXPECT_NE(enText, cnText);
}
