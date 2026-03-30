// CGroup and CGroupCollection implementation.
// Validates: Requirements 7.1, 7.2, 7.3

#include "group.h"
#include "contact_manager.h"
#include "presence_provider_factory.h"

#include <cstring>
#include <new>

namespace OutlookIMPlugin {

// ══════════════════════════════════════════════════════════════════════════
// CGroup
// ══════════════════════════════════════════════════════════════════════════

CGroup::CGroup(const GroupData& data, CContactManager* contactManager)
    : m_name(data.name)
{
    if (!contactManager) {
        return;
    }

    // Resolve each member URI to a CContact* via the contact manager
    for (const auto& uri : data.memberUris) {
        UCCollaborationLib::IContact* iContact = nullptr;
        BSTR bstrUri = AllocBSTR(uri);
        HRESULT hr = contactManager->GetContactByUri(bstrUri, &iContact);
#ifdef _WIN32
        ::SysFreeString(bstrUri);
#else
        delete[] bstrUri;
#endif
        if (SUCCEEDED(hr) && iContact) {
            // GetContactByUri already AddRef'd for us; store the pointer.
            // We know the concrete type because CContactManager creates CContact objects.
            m_members.push_back(static_cast<CContact*>(iContact));
        }
    }
}

CGroup::~CGroup() {
    std::lock_guard<std::mutex> lock(m_mutex);
    for (auto* contact : m_members) {
        if (contact) {
            contact->Release();
        }
    }
    m_members.clear();
}

// ── IUnknown ──────────────────────────────────────────────────────────────

HRESULT STDMETHODCALLTYPE CGroup::QueryInterface(REFIID riid, void** ppvObject) {
    COM_TRY_BEGIN

    if (!ppvObject) {
        return E_INVALIDARG;
    }
    *ppvObject = nullptr;

    if (riid == IID_IUnknown) {
        *ppvObject = static_cast<IUnknown*>(
            static_cast<UCCollaborationLib::IGroup*>(this));
    } else if (riid == UCCollaborationLib::IID_IGroup) {
        *ppvObject = static_cast<UCCollaborationLib::IGroup*>(this);
    } else {
        return E_NOINTERFACE;
    }

    AddRef();
    return S_OK;

    COM_TRY_END(L"CGroup")
}

ULONG STDMETHODCALLTYPE CGroup::AddRef() {
    return ++m_refCount;
}

ULONG STDMETHODCALLTYPE CGroup::Release() {
    ULONG count = --m_refCount;
    if (count == 0) {
        delete this;
    }
    return count;
}

// ── IGroup ────────────────────────────────────────────────────────────────

HRESULT STDMETHODCALLTYPE CGroup::get_Name(BSTR* name) {
    COM_TRY_BEGIN

    if (!name) {
        return E_INVALIDARG;
    }

    std::lock_guard<std::mutex> lock(m_mutex);
    *name = AllocBSTR(m_name);
    return S_OK;

    COM_TRY_END(L"CGroup")
}

HRESULT STDMETHODCALLTYPE CGroup::get_Count(int* count) {
    COM_TRY_BEGIN

    if (!count) {
        return E_INVALIDARG;
    }

    std::lock_guard<std::mutex> lock(m_mutex);
    *count = static_cast<int>(m_members.size());
    return S_OK;

    COM_TRY_END(L"CGroup")
}

HRESULT STDMETHODCALLTYPE CGroup::get_Item(int index, UCCollaborationLib::IContact** contact) {
    COM_TRY_BEGIN

    if (!contact) {
        return E_INVALIDARG;
    }
    *contact = nullptr;

    std::lock_guard<std::mutex> lock(m_mutex);

    if (index < 0 || index >= static_cast<int>(m_members.size())) {
        return E_BOUNDS;
    }

    CContact* member = m_members[static_cast<size_t>(index)];
    member->AddRef();
    *contact = static_cast<UCCollaborationLib::IContact*>(member);
    return S_OK;

    COM_TRY_END(L"CGroup")
}

// ── Accessors ─────────────────────────────────────────────────────────────

size_t CGroup::GetMemberCount() const {
    std::lock_guard<std::mutex> lock(m_mutex);
    return m_members.size();
}

// ── BSTR helper ───────────────────────────────────────────────────────────

BSTR CGroup::AllocBSTR(const std::wstring& str) {
#ifdef _WIN32
    return ::SysAllocString(str.c_str());
#else
    if (str.empty()) {
        wchar_t* bstr = new (std::nothrow) wchar_t[1];
        if (bstr) bstr[0] = L'\0';
        return bstr;
    }
    size_t len = str.size();
    wchar_t* bstr = new (std::nothrow) wchar_t[len + 1];
    if (bstr) {
        std::memcpy(bstr, str.c_str(), len * sizeof(wchar_t));
        bstr[len] = L'\0';
    }
    return bstr;
#endif
}

// ══════════════════════════════════════════════════════════════════════════
// CGroupCollection
// ══════════════════════════════════════════════════════════════════════════

CGroupCollection::CGroupCollection() = default;

CGroupCollection::~CGroupCollection() {
    ClearGroups();
}

// ── IUnknown ──────────────────────────────────────────────────────────────

HRESULT STDMETHODCALLTYPE CGroupCollection::QueryInterface(REFIID riid, void** ppvObject) {
    COM_TRY_BEGIN

    if (!ppvObject) {
        return E_INVALIDARG;
    }
    *ppvObject = nullptr;

    if (riid == IID_IUnknown) {
        *ppvObject = static_cast<IUnknown*>(
            static_cast<UCCollaborationLib::IGroupCollection*>(this));
    } else if (riid == UCCollaborationLib::IID_IGroupCollection) {
        *ppvObject = static_cast<UCCollaborationLib::IGroupCollection*>(this);
    } else {
        return E_NOINTERFACE;
    }

    AddRef();
    return S_OK;

    COM_TRY_END(L"CGroupCollection")
}

ULONG STDMETHODCALLTYPE CGroupCollection::AddRef() {
    return ++m_refCount;
}

ULONG STDMETHODCALLTYPE CGroupCollection::Release() {
    ULONG count = --m_refCount;
    if (count == 0) {
        delete this;
    }
    return count;
}

// ── IGroupCollection ──────────────────────────────────────────────────────

HRESULT STDMETHODCALLTYPE CGroupCollection::get_Count(int* count) {
    COM_TRY_BEGIN

    if (!count) {
        return E_INVALIDARG;
    }

    std::lock_guard<std::mutex> lock(m_mutex);
    *count = static_cast<int>(m_groups.size());
    return S_OK;

    COM_TRY_END(L"CGroupCollection")
}

HRESULT STDMETHODCALLTYPE CGroupCollection::get_Item(int index, UCCollaborationLib::IGroup** group) {
    COM_TRY_BEGIN

    if (!group) {
        return E_INVALIDARG;
    }
    *group = nullptr;

    std::lock_guard<std::mutex> lock(m_mutex);

    if (index < 0 || index >= static_cast<int>(m_groups.size())) {
        return E_BOUNDS;
    }

    CGroup* g = m_groups[static_cast<size_t>(index)];
    g->AddRef();
    *group = static_cast<UCCollaborationLib::IGroup*>(g);
    return S_OK;

    COM_TRY_END(L"CGroupCollection")
}

// ── Factory / update methods ──────────────────────────────────────────────

CGroupCollection* CGroupCollection::CreateFromProvider(CContactManager* contactManager) {
    CGroupCollection* collection = new (std::nothrow) CGroupCollection();
    if (!collection) {
        return nullptr;
    }

    collection->UpdateFromProvider(contactManager);
    return collection;
}

void CGroupCollection::UpdateFromProvider(CContactManager* contactManager) {
    auto provider = PresenceProviderFactory::Instance().GetProvider();
    if (!provider) {
        return;
    }

    std::vector<GroupData> groupDataList = provider->QueryGroups();

    std::lock_guard<std::mutex> lock(m_mutex);

    // Release existing groups
    for (auto* g : m_groups) {
        if (g) {
            g->Release();
        }
    }
    m_groups.clear();

    // Build new groups from provider data
    for (const auto& gd : groupDataList) {
        CGroup* group = new (std::nothrow) CGroup(gd, contactManager);
        if (group) {
            m_groups.push_back(group);
        }
    }
}

// ── Accessors ─────────────────────────────────────────────────────────────

size_t CGroupCollection::GetGroupCount() const {
    std::lock_guard<std::mutex> lock(m_mutex);
    return m_groups.size();
}

// ── Internal ──────────────────────────────────────────────────────────────

void CGroupCollection::ClearGroups() {
    std::lock_guard<std::mutex> lock(m_mutex);
    for (auto* g : m_groups) {
        if (g) {
            g->Release();
        }
    }
    m_groups.clear();
}

} // namespace OutlookIMPlugin
