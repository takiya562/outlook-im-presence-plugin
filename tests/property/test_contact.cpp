// Feature: outlook-im-presence-plugin, Property 6: 联系人查询返回有效对象
// Validates: Requirements 4.1
//
// For any random SIP URI string, constructing a CContact and calling get_Uri()
// returns the same URI that was passed to the constructor.

#include <gtest/gtest.h>
#include <rapidcheck.h>
#include <rapidcheck/gtest.h>

#include "contact.h"

#ifdef _WIN32
#include <windows.h>
#include <oleauto.h>
static void FreeBSTR(BSTR bstr) { ::SysFreeString(bstr); }
#else
static void FreeBSTR(BSTR bstr) { delete[] bstr; }
#endif

using namespace OutlookIMPlugin;

// Generator: random SIP URI in the form sip:user@domain.com
static rc::Gen<std::wstring> genSipUri() {
    return rc::gen::map(
        rc::gen::tuple(
            rc::gen::nonEmpty(rc::gen::container<std::string>(rc::gen::inRange('a', 'z'))),
            rc::gen::nonEmpty(rc::gen::container<std::string>(rc::gen::inRange('a', 'z')))
        ),
        [](const std::tuple<std::string, std::string>& parts) -> std::wstring {
            const auto& user = std::get<0>(parts);
            const auto& domain = std::get<1>(parts);
            std::wstring uri = L"sip:";
            for (char c : user) uri += static_cast<wchar_t>(c);
            uri += L"@";
            for (char c : domain) uri += static_cast<wchar_t>(c);
            uri += L".com";
            return uri;
        }
    );
}

// Property 6: For any random SIP URI, constructing a CContact and calling
// get_Uri() returns the same URI.
RC_GTEST_PROP(ContactQuery, GetUriReturnsConstructorUri, ()) {
    auto sipUri = *genSipUri();

    // Heap-allocate to match COM lifetime semantics (ref-counted).
    auto* contact = new CContact(sipUri);

    BSTR bstrUri = nullptr;
    HRESULT hr = contact->get_Uri(&bstrUri);
    RC_ASSERT(SUCCEEDED(hr));
    RC_ASSERT(bstrUri != nullptr);

    std::wstring returned(bstrUri);
    FreeBSTR(bstrUri);

    RC_ASSERT(returned == sipUri);

    // Release the COM object (ref count drops to 0 → deletes itself)
    contact->Release();
}

// Feature: outlook-im-presence-plugin, Property 7: 在线状态数据映射正确性
// Validates: Requirements 4.2
//
// For any random PresenceData, after calling UpdatePresence on a CContact,
// GetContactInformation for each ContactInformationType returns a VARIANT
// whose value matches the corresponding field in the PresenceData.

using UCCollaborationLib::ContactInformationType;
using UCCollaborationLib::ContactAvailability;
using UCCollaborationLib::ContactActivity;

// Generator: random ContactAvailability from all valid enum values
static rc::Gen<ContactAvailability> genAvailability() {
    return rc::gen::element(
        ContactAvailability::Free,
        ContactAvailability::FreeIdle,
        ContactAvailability::Busy,
        ContactAvailability::BusyIdle,
        ContactAvailability::DoNotDisturb,
        ContactAvailability::TemporarilyAway,
        ContactAvailability::Away,
        ContactAvailability::Offline
    );
}

// Generator: random ContactActivity from all valid enum values
static rc::Gen<ContactActivity> genActivity() {
    return rc::gen::element(
        ContactActivity::Available,
        ContactActivity::InACall,
        ContactActivity::InAMeeting,
        ContactActivity::OutOfOffice,
        ContactActivity::Presenting,
        ContactActivity::Away,
        ContactActivity::Offline
    );
}

// Generator: random wide string (ASCII letters only, to keep things simple)
static rc::Gen<std::wstring> genWideString() {
    return rc::gen::map(
        rc::gen::container<std::string>(rc::gen::inRange('a', 'z')),
        [](const std::string& s) -> std::wstring {
            std::wstring ws;
            ws.reserve(s.size());
            for (char c : s) ws += static_cast<wchar_t>(c);
            return ws;
        }
    );
}

// Property 7: For any random PresenceData, UpdatePresence followed by
// GetContactInformation returns matching values for every field.
RC_GTEST_PROP(ContactPresenceMapping, GetContactInfoMatchesPresenceData, ()) {
    // Generate random PresenceData
    auto availability = *genAvailability();
    auto activity     = *genActivity();
    auto displayName  = *genWideString();
    auto statusText   = *genWideString();
    auto photoUrl     = *genWideString();

    PresenceData pd;
    pd.availability = availability;
    pd.activity     = activity;
    pd.displayName  = displayName;
    pd.statusText   = statusText;
    pd.photoUrl     = photoUrl;

    // Create contact and update presence
    auto* contact = new CContact(L"sip:test@example.com");
    contact->UpdatePresence(pd);

    // ── Availability (VT_I4) ──────────────────────────────────────────
    {
        VARIANT v{};
        HRESULT hr = contact->GetContactInformation(
            ContactInformationType::Availability, &v);
        RC_ASSERT(SUCCEEDED(hr));
        RC_ASSERT(v.vt == VT_I4);
        RC_ASSERT(v.lVal == static_cast<long>(static_cast<int>(availability)));
    }

    // ── Activity (VT_I4) ──────────────────────────────────────────────
    {
        VARIANT v{};
        HRESULT hr = contact->GetContactInformation(
            ContactInformationType::Activity, &v);
        RC_ASSERT(SUCCEEDED(hr));
        RC_ASSERT(v.vt == VT_I4);
        RC_ASSERT(v.lVal == static_cast<long>(static_cast<int>(activity)));
    }

    // ── DisplayName (VT_BSTR) ─────────────────────────────────────────
    {
        VARIANT v{};
        HRESULT hr = contact->GetContactInformation(
            ContactInformationType::DisplayName, &v);
        RC_ASSERT(SUCCEEDED(hr));
        RC_ASSERT(v.vt == VT_BSTR);
        RC_ASSERT(v.bstrVal != nullptr);
        std::wstring returned(v.bstrVal);
        FreeBSTR(v.bstrVal);
        RC_ASSERT(returned == displayName);
    }

    // ── StatusText (VT_BSTR) ──────────────────────────────────────────
    {
        VARIANT v{};
        HRESULT hr = contact->GetContactInformation(
            ContactInformationType::StatusText, &v);
        RC_ASSERT(SUCCEEDED(hr));
        RC_ASSERT(v.vt == VT_BSTR);
        RC_ASSERT(v.bstrVal != nullptr);
        std::wstring returned(v.bstrVal);
        FreeBSTR(v.bstrVal);
        RC_ASSERT(returned == statusText);
    }

    // ── PhotoUrl (VT_BSTR) ────────────────────────────────────────────
    {
        VARIANT v{};
        HRESULT hr = contact->GetContactInformation(
            ContactInformationType::PhotoUrl, &v);
        RC_ASSERT(SUCCEEDED(hr));
        RC_ASSERT(v.vt == VT_BSTR);
        RC_ASSERT(v.bstrVal != nullptr);
        std::wstring returned(v.bstrVal);
        FreeBSTR(v.bstrVal);
        RC_ASSERT(returned == photoUrl);
    }

    contact->Release();
}
