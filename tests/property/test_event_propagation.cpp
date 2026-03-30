// Feature: outlook-im-presence-plugin, Property 11: 状态变更事件传播
// Validates: Requirements 5.4
//
// For any subscribed contact, when the communication layer pushes a presence
// update via PresenceUpdateCallback, the corresponding IContact object should
// fire OnContactInformationChanged, and GetContactInformation should return
// the updated values.

#include <gtest/gtest.h>
#include <rapidcheck.h>
#include <rapidcheck/gtest.h>
#include <gmock/gmock.h>

#include "contact_manager.h"
#include "contact.h"
#include "presence_data.h"
#include "uc_collaboration_lib.h"

#ifdef _WIN32
#include <windows.h>
#include <oleauto.h>
static void FreeBSTR(BSTR bstr) { ::SysFreeString(bstr); }
#else
static void FreeBSTR(BSTR bstr) { delete[] bstr; }
#endif

using namespace OutlookIMPlugin;
using UCCollaborationLib::ContactInformationType;
using UCCollaborationLib::ContactAvailability;
using UCCollaborationLib::ContactActivity;

// ── Generators (same as test_contact.cpp) ─────────────────────────────────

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

// ── Spy event sink ────────────────────────────────────────────────────────

class SpyContactEventSink : public UCCollaborationLib::_IContactEvents {
public:
    int fireCount = 0;
    UCCollaborationLib::IContact* lastContact = nullptr;

    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID, void** ppv) override {
        if (ppv) *ppv = nullptr;
        return E_NOINTERFACE;
    }
    ULONG STDMETHODCALLTYPE AddRef() override { return 1; }
    ULONG STDMETHODCALLTYPE Release() override { return 1; }

    HRESULT STDMETHODCALLTYPE OnContactInformationChanged(
        UCCollaborationLib::IContact* contact,
        UCCollaborationLib::ContactInformationType*,
        int) override
    {
        ++fireCount;
        lastContact = contact;
        return S_OK;
    }
};

// ── Property 11 ───────────────────────────────────────────────────────────

RC_GTEST_PROP(EventPropagation, PresenceUpdateFiresEventAndUpdatesData, ()) {
    // 1. Generate random SIP URI and random PresenceData
    auto sipUri      = *genSipUri();
    auto availability = *genAvailability();
    auto activity     = *genActivity();
    auto displayName  = *genWideString();
    auto statusText   = *genWideString();
    auto photoUrl     = *genWideString();

    PresenceData data;
    data.availability = availability;
    data.activity     = activity;
    data.displayName  = displayName;
    data.statusText   = statusText;
    data.photoUrl     = photoUrl;

    // 2. Create CContactManager, get a contact via GetContactByUri
    auto* mgr = new CContactManager();

    UCCollaborationLib::IContact* iContact = nullptr;
    BSTR bstrUri = nullptr;
#ifdef _WIN32
    bstrUri = ::SysAllocString(sipUri.c_str());
#else
    bstrUri = new wchar_t[sipUri.size() + 1];
    std::memcpy(bstrUri, sipUri.c_str(), sipUri.size() * sizeof(wchar_t));
    bstrUri[sipUri.size()] = L'\0';
#endif

    HRESULT hr = mgr->GetContactByUri(bstrUri, &iContact);
    RC_ASSERT(SUCCEEDED(hr));
    RC_ASSERT(iContact != nullptr);

    // Cast to CContact* to access AddSink/RemoveSink
    CContact* contact = static_cast<CContact*>(iContact);

    // 3. Attach a spy event sink to the contact
    SpyContactEventSink sink;
    contact->AddSink(&sink);

    // 4. Call mgr->OnPresenceUpdate(uri, data)
    mgr->OnPresenceUpdate(sipUri, data);

    // 5. Verify: event sink was called
    RC_ASSERT(sink.fireCount == 1);
    RC_ASSERT(sink.lastContact == contact);

    // 5. Verify: GetContactInformation returns the updated values

    // Availability
    {
        VARIANT v{};
        hr = contact->GetContactInformation(ContactInformationType::Availability, &v);
        RC_ASSERT(SUCCEEDED(hr));
        RC_ASSERT(v.vt == VT_I4);
        RC_ASSERT(v.lVal == static_cast<long>(static_cast<int>(availability)));
    }

    // Activity
    {
        VARIANT v{};
        hr = contact->GetContactInformation(ContactInformationType::Activity, &v);
        RC_ASSERT(SUCCEEDED(hr));
        RC_ASSERT(v.vt == VT_I4);
        RC_ASSERT(v.lVal == static_cast<long>(static_cast<int>(activity)));
    }

    // DisplayName
    {
        VARIANT v{};
        hr = contact->GetContactInformation(ContactInformationType::DisplayName, &v);
        RC_ASSERT(SUCCEEDED(hr));
        RC_ASSERT(v.vt == VT_BSTR);
        RC_ASSERT(v.bstrVal != nullptr);
        std::wstring returned(v.bstrVal);
        FreeBSTR(v.bstrVal);
        RC_ASSERT(returned == displayName);
    }

    // StatusText
    {
        VARIANT v{};
        hr = contact->GetContactInformation(ContactInformationType::StatusText, &v);
        RC_ASSERT(SUCCEEDED(hr));
        RC_ASSERT(v.vt == VT_BSTR);
        RC_ASSERT(v.bstrVal != nullptr);
        std::wstring returned(v.bstrVal);
        FreeBSTR(v.bstrVal);
        RC_ASSERT(returned == statusText);
    }

    // PhotoUrl
    {
        VARIANT v{};
        hr = contact->GetContactInformation(ContactInformationType::PhotoUrl, &v);
        RC_ASSERT(SUCCEEDED(hr));
        RC_ASSERT(v.vt == VT_BSTR);
        RC_ASSERT(v.bstrVal != nullptr);
        std::wstring returned(v.bstrVal);
        FreeBSTR(v.bstrVal);
        RC_ASSERT(returned == photoUrl);
    }

    // Cleanup
    contact->RemoveSink(&sink);
    FreeBSTR(bstrUri);
    iContact->Release();
    mgr->Release();
}
