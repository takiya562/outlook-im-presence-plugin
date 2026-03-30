#pragma once
// CGroup and CGroupCollection — COM classes implementing IGroup, IGroupCollection.
// Provides contact group management, populated from IIMPresenceProvider::QueryGroups().
// Validates: Requirements 7.1, 7.2, 7.3

#include "uc_collaboration_lib.h"
#include "com_error_handling.h"
#include "presence_data.h"
#include "contact.h"

#include <atomic>
#include <string>
#include <vector>

namespace OutlookIMPlugin {

// Forward declaration
class CContactManager;

// ── CGroup ────────────────────────────────────────────────────────────────

class CGroup : public UCCollaborationLib::IGroup {
public:
    CGroup(const GroupData& data, CContactManager* contactManager);
    virtual ~CGroup();

    // ── IUnknown ──────────────────────────────────────────────────────────
    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid, void** ppvObject) override;
    ULONG   STDMETHODCALLTYPE AddRef() override;
    ULONG   STDMETHODCALLTYPE Release() override;

    // ── IGroup ────────────────────────────────────────────────────────────
    HRESULT STDMETHODCALLTYPE get_Name(BSTR* name) override;
    HRESULT STDMETHODCALLTYPE get_Count(int* count) override;
    HRESULT STDMETHODCALLTYPE get_Item(int index, UCCollaborationLib::IContact** contact) override;

    // ── Accessors (for testing) ───────────────────────────────────────────
    const std::wstring& GetGroupName() const { return m_name; }
    size_t GetMemberCount() const;

private:
    CGroup(const CGroup&) = delete;
    CGroup& operator=(const CGroup&) = delete;

    static BSTR AllocBSTR(const std::wstring& str);

    std::wstring              m_name;
    std::vector<CContact*>    m_members;
    mutable std::mutex        m_mutex;
    std::atomic<ULONG>        m_refCount{1};
};

// ── CGroupCollection ─────────────────────────────────────────────────────

class CGroupCollection : public UCCollaborationLib::IGroupCollection {
public:
    CGroupCollection();
    virtual ~CGroupCollection();

    // ── IUnknown ──────────────────────────────────────────────────────────
    HRESULT STDMETHODCALLTYPE QueryInterface(REFIID riid, void** ppvObject) override;
    ULONG   STDMETHODCALLTYPE AddRef() override;
    ULONG   STDMETHODCALLTYPE Release() override;

    // ── IGroupCollection ──────────────────────────────────────────────────
    HRESULT STDMETHODCALLTYPE get_Count(int* count) override;
    HRESULT STDMETHODCALLTYPE get_Item(int index, UCCollaborationLib::IGroup** group) override;

    // ── Factory / update methods ──────────────────────────────────────────
    static CGroupCollection* CreateFromProvider(CContactManager* contactManager);
    void UpdateFromProvider(CContactManager* contactManager);

    // ── Accessors (for testing) ───────────────────────────────────────────
    size_t GetGroupCount() const;

private:
    CGroupCollection(const CGroupCollection&) = delete;
    CGroupCollection& operator=(const CGroupCollection&) = delete;

    void ClearGroups();

    std::vector<CGroup*>  m_groups;
    mutable std::mutex    m_mutex;
    std::atomic<ULONG>    m_refCount{1};
};

} // namespace OutlookIMPlugin
