#pragma once
// UCCollaborationLib interface definitions
// Mirrors the COM interfaces defined by Microsoft Office for IM integration.
// Reference: https://learn.microsoft.com/en-us/office/client-developer/shared/integrating-im-applications-with-office

#ifdef _WIN32
#include <windows.h>
#include <unknwn.h>
#include <oaidl.h>
#else
// Minimal stubs for non-Windows builds (testing only)
#include "win32_stubs.h"
#endif

#include <cstdint>

// novtable is MSVC-specific; ignore on other compilers
#if defined(_MSC_VER)
#define UC_NOVTABLE __declspec(novtable)
#else
#define UC_NOVTABLE
#endif

namespace UCCollaborationLib {

// ── GUIDs ─────────────────────────────────────────────────────────────────
// {A7322B68-D6A2-4E11-A45C-E3B20B6A2C78}
static const GUID IID_IUCOfficeIntegration =
    {0xA7322B68, 0xD6A2, 0x4E11, {0xA4, 0x5C, 0xE3, 0xB2, 0x0B, 0x6A, 0x2C, 0x78}};

// {B1D398DE-5C7A-4E3F-8A9B-1F2E3D4C5B6A}
static const GUID IID_ILyncClient =
    {0xB1D398DE, 0x5C7A, 0x4E3F, {0x8A, 0x9B, 0x1F, 0x2E, 0x3D, 0x4C, 0x5B, 0x6A}};

// {C2E498EF-6D8B-4F40-9BAC-2F3E4D5C6B7B}
static const GUID IID_IContactManager =
    {0xC2E498EF, 0x6D8B, 0x4F40, {0x9B, 0xAC, 0x2F, 0x3E, 0x4D, 0x5C, 0x6B, 0x7B}};

// {D3F5A9F0-7E9C-4051-ACBD-3F4E5D6C7B8C}
static const GUID IID_IContact =
    {0xD3F5A9F0, 0x7E9C, 0x4051, {0xAC, 0xBD, 0x3F, 0x4E, 0x5D, 0x6C, 0x7B, 0x8C}};

// {E4F6BAF1-8FAD-4162-BDCE-4F5E6D7C8B9D}
static const GUID IID_IContact2 =
    {0xE4F6BAF1, 0x8FAD, 0x4162, {0xBD, 0xCE, 0x4F, 0x5E, 0x6D, 0x7C, 0x8B, 0x9D}};

// {F5F7CBF2-9FBE-4273-CEDF-5F6E7D8C9BAE}
static const GUID IID_IContactSubscription =
    {0xF5F7CBF2, 0x9FBE, 0x4273, {0xCE, 0xDF, 0x5F, 0x6E, 0x7D, 0x8C, 0x9B, 0xAE}};

// {06F8DCF3-A0CF-4384-DFEF-6F7E8D9CABAF}
static const GUID IID_IAutomation =
    {0x06F8DCF3, 0xA0CF, 0x4384, {0xDF, 0xEF, 0x6F, 0x7E, 0x8D, 0x9C, 0xAB, 0xAF}};

// {17F9EDF4-B1DF-4495-EFF0-7F8E9DADBCB0}
static const GUID IID_IGroup =
    {0x17F9EDF4, 0xB1DF, 0x4495, {0xEF, 0xF0, 0x7F, 0x8E, 0x9D, 0xAD, 0xBC, 0xB0}};

// {28FAFEF5-C2EF-45A6-F001-8F9EADBECDB1}
static const GUID IID_IGroupCollection =
    {0x28FAFEF5, 0xC2EF, 0x45A6, {0xF0, 0x01, 0x8F, 0x9E, 0xAD, 0xBE, 0xCD, 0xB1}};

// {39FBFFF6-D3FF-46B7-0112-9FAFBDCFDEC2}
static const GUID IID_ILocaleString =
    {0x39FBFFF6, 0xD3FF, 0x46B7, {0x01, 0x12, 0x9F, 0xAF, 0xBD, 0xCF, 0xDE, 0xC2}};

// {4AFC00F7-E4FF-47C8-1223-AFBFCDDFEFD3}
static const GUID IID_ISelf =
    {0x4AFC00F7, 0xE4FF, 0x47C8, {0x12, 0x23, 0xAF, 0xBF, 0xCD, 0xDF, 0xEF, 0xD3}};

// ── Enumerations ──────────────────────────────────────────────────────────

enum class ClientState : int {
    NotRunning   = 0,
    Initializing = 1,
    SignedIn     = 2,
    SignedOut    = 3
};

enum class ContactAvailability : int {
    Free            = 3500,
    FreeIdle        = 4500,
    Busy            = 6500,
    BusyIdle        = 7500,
    DoNotDisturb    = 9500,
    TemporarilyAway = 12500,
    Away            = 15500,
    Offline         = 18500
};

enum class ContactActivity : int {
    Available   = 0,
    InACall     = 1,
    InAMeeting  = 2,
    OutOfOffice = 3,
    Presenting  = 4,
    Away        = 5,
    Offline     = 6
};

enum class ContactInformationType : int {
    Availability     = 0,
    Activity         = 1,
    DisplayName      = 2,
    EmailAddress     = 3,
    StatusText       = 4,
    PhotoUrl         = 5,
    Title            = 6,
    Company          = 7,
    Department       = 8,
    ContactEndpoints = 9
};

enum class ContactSubscriptionRefreshRate : int {
    Low    = 0,
    Medium = 1,
    High   = 2
};

// OIFeature flags returned by GetSupportedFeatures
enum OIFeature : unsigned int {
    oiFeatureNone     = 0x0000,
    oiFeaturePresence = 0x0001,  // ucPresence
    oiFeatureIM       = 0x0002,
    oiFeatureCall     = 0x0004,
    oiFeatureVideo    = 0x0008
};

// ── Forward declarations ──────────────────────────────────────────────────
struct ILyncClient;
struct IContactManager;
struct IContact;
struct IContact2;
struct IContactSubscription;
struct IAutomation;
struct IGroup;
struct IGroupCollection;
struct ILocaleString;
struct ISelf;

// ── Interface definitions ─────────────────────────────────────────────────

// IUCOfficeIntegration — entry point for Office IM integration
struct UC_NOVTABLE IUCOfficeIntegration : public IUnknown {
    virtual HRESULT STDMETHODCALLTYPE GetAuthenticationInfo(
        BSTR version, BSTR* authInfo) = 0;
    virtual HRESULT STDMETHODCALLTYPE GetInterface(
        BSTR interfaceName, IUnknown** ppInterface) = 0;
    virtual HRESULT STDMETHODCALLTYPE GetSupportedFeatures(
        OIFeature* features) = 0;
};

// _IUCOfficeIntegrationEvents — event sink for shutdown notification
struct UC_NOVTABLE _IUCOfficeIntegrationEvents : public IUnknown {
    virtual HRESULT STDMETHODCALLTYPE OnShuttingDown() = 0;
};

// ISelf — represents the currently signed-in user
struct UC_NOVTABLE ISelf : public IUnknown {
    virtual HRESULT STDMETHODCALLTYPE get_Uri(BSTR* uri) = 0;
    virtual HRESULT STDMETHODCALLTYPE GetContactInformation(
        ContactInformationType type, VARIANT* value) = 0;
};

// ILyncClient — IM client proxy
struct UC_NOVTABLE ILyncClient : public IUnknown {
    virtual HRESULT STDMETHODCALLTYPE get_State(ClientState* state) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_Self(ISelf** self) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_ContactManager(
        IContactManager** contactManager) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_Uri(BSTR* uri) = 0;
};

// _ILyncClientEvents — event sink for client state changes
struct UC_NOVTABLE _ILyncClientEvents : public IUnknown {
    virtual HRESULT STDMETHODCALLTYPE OnStateChanged(
        ClientState newState) = 0;
};

// IContactManager — manages contacts and subscriptions
struct UC_NOVTABLE IContactManager : public IUnknown {
    virtual HRESULT STDMETHODCALLTYPE GetContactByUri(
        BSTR uri, IContact** contact) = 0;
    virtual HRESULT STDMETHODCALLTYPE CreateSubscription(
        IContactSubscription** subscription) = 0;
    virtual HRESULT STDMETHODCALLTYPE Lookup(
        BSTR uri, IContact** contact) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_Groups(
        IGroupCollection** groups) = 0;
};

// IContact — single contact with presence information
struct UC_NOVTABLE IContact : public IUnknown {
    virtual HRESULT STDMETHODCALLTYPE GetContactInformation(
        ContactInformationType type, VARIANT* value) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_Uri(BSTR* uri) = 0;
};

// IContact2 — extended contact interface
struct UC_NOVTABLE IContact2 : public IContact {
    virtual HRESULT STDMETHODCALLTYPE GetContactInformationEx(
        ContactInformationType type, VARIANT* value) = 0;
};

// _IContactEvents — event sink for contact information changes
struct UC_NOVTABLE _IContactEvents : public IUnknown {
    virtual HRESULT STDMETHODCALLTYPE OnContactInformationChanged(
        IContact* contact, ContactInformationType* changedTypes,
        int typeCount) = 0;
};

// IContactSubscription — manages presence subscriptions
struct UC_NOVTABLE IContactSubscription : public IUnknown {
    virtual HRESULT STDMETHODCALLTYPE AddContact(IContact* contact) = 0;
    virtual HRESULT STDMETHODCALLTYPE Subscribe(
        ContactSubscriptionRefreshRate refreshRate) = 0;
    virtual HRESULT STDMETHODCALLTYPE Unsubscribe() = 0;
};

// IAutomation — conversation automation
struct UC_NOVTABLE IAutomation : public IUnknown {
    virtual HRESULT STDMETHODCALLTYPE StartConversation(
        int modality, SAFEARRAY* uris, VARIANT context,
        IUnknown** asyncResult) = 0;
};

// ILocaleString — localized string value
struct UC_NOVTABLE ILocaleString : public IUnknown {
    virtual HRESULT STDMETHODCALLTYPE get_Value(BSTR* value) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_LocaleId(LCID* localeId) = 0;
};

// IGroup — contact group
struct UC_NOVTABLE IGroup : public IUnknown {
    virtual HRESULT STDMETHODCALLTYPE get_Name(BSTR* name) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_Count(int* count) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_Item(int index, IContact** contact) = 0;
};

// IGroupCollection — collection of contact groups
struct UC_NOVTABLE IGroupCollection : public IUnknown {
    virtual HRESULT STDMETHODCALLTYPE get_Count(int* count) = 0;
    virtual HRESULT STDMETHODCALLTYPE get_Item(int index, IGroup** group) = 0;
};

} // namespace UCCollaborationLib
