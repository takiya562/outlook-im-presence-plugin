// Property tests for contact group data synchronization.
// Feature: outlook-im-presence-plugin, Property 14: contact group data sync
// Validates: Requirements 7.2, 7.3

#include <gtest/gtest.h>
#include <rapidcheck.h>
#include <rapidcheck/gtest.h>
#include <gmock/gmock.h>

#include "group.h"
#include "contact_manager.h"
#include "presence_provider_factory.h"
#include "mock_presence_provider.h"

#include <algorithm>

using namespace OutlookIMPlugin;
using ::testing::_;
using ::testing::Return;

// Generator: random SIP URI
static rc::Gen<std::wstring> genSipUri() {
    return rc::gen::map(
        rc::gen::tuple(
            rc::gen::nonEmpty(rc::gen::container<std::string>(rc::gen::inRange('a', 'z'))),
            rc::gen::nonEmpty(rc::gen::container<std::string>(rc::gen::inRange('a', 'z')))),
        [](const std::tuple<std::string, std::string>& p) -> std::wstring {
            const auto& u = std::get<0>(p);
            const auto& d = std::get<1>(p);
            std::wstring uri = L"sip:";
            for (char c : u) uri += static_cast<wchar_t>(c);
            uri += L"@";
            for (char c : d) uri += static_cast<wchar_t>(c);
            uri += L".com";
            return uri;
        });
}

// Generator: random group name (wide string)
static rc::Gen<std::wstring> genGroupName() {
    return rc::gen::map(
        rc::gen::nonEmpty(rc::gen::container<std::string>(rc::gen::inRange('A', 'Z'))),
        [](const std::string& s) -> std::wstring {
            std::wstring name = L"Group_";
            for (char c : s) name += static_cast<wchar_t>(c);
            return name;
        });
}

// Generator: a single GroupData with random name and member URIs
static rc::Gen<GroupData> genGroupData() {
    return rc::gen::map(
        rc::gen::tuple(
            genGroupName(),
            rc::gen::container<std::vector<std::wstring>>(genSipUri())),
        [](const std::tuple<std::wstring, std::vector<std::wstring>>& t) -> GroupData {
            GroupData gd;
            gd.name = std::get<0>(t);
            gd.memberUris = std::get<1>(t);
            return gd;
        });
}

// Generator: a list of GroupData (0..N groups)
static rc::Gen<std::vector<GroupData>> genGroupDataList() {
    return rc::gen::container<std::vector<GroupData>>(genGroupData());
}

// ---------------------------------------------------------------------------
// Feature: outlook-im-presence-plugin, Property 14: contact group data sync
// Validates: Requirements 7.2, 7.3
//
// For any random set of group data returned by the IM provider,
// CGroupCollection::CreateFromProvider must produce a collection where:
//   - group count matches the provider data count
//   - each group name matches the corresponding provider group name
//   - each group member count matches
//   - each group member URI matches
// ---------------------------------------------------------------------------

RC_GTEST_PROP(GroupDataSync,
              CollectionMatchesProviderData, ()) {
    // 1. Generate random group data
    auto groupDataList = *genGroupDataList();

    // 2. Set up mock provider to return those groups
    auto mockProvider = std::make_shared<MockPresenceProvider>();
    EXPECT_CALL(*mockProvider, QueryGroups())
        .WillOnce(Return(groupDataList));
    // Allow any calls to other mock methods
    EXPECT_CALL(*mockProvider, Subscribe(_)).Times(testing::AnyNumber());
    EXPECT_CALL(*mockProvider, Unsubscribe(_)).Times(testing::AnyNumber());
    EXPECT_CALL(*mockProvider, SetPresenceUpdateCallback(_)).Times(testing::AnyNumber());
    EXPECT_CALL(*mockProvider, SetConnectionStateCallback(_)).Times(testing::AnyNumber());

    PresenceProviderFactory::Instance().SetProvider(mockProvider);

    // 3. Create CContactManager and CGroupCollection
    auto* contactManager = new CContactManager();
    CGroupCollection* collection = CGroupCollection::CreateFromProvider(contactManager);
    RC_ASSERT(collection != nullptr);

    // 4. Verify group count matches
    RC_ASSERT(collection->GetGroupCount() == groupDataList.size());

    // 5. Verify each group's name and member data
    for (size_t i = 0; i < groupDataList.size(); ++i) {
        UCCollaborationLib::IGroup* iGroup = nullptr;
        HRESULT hr = collection->get_Item(static_cast<int>(i), &iGroup);
        RC_ASSERT(SUCCEEDED(hr));
        RC_ASSERT(iGroup != nullptr);

        // Verify group name
        BSTR bstrName = nullptr;
        hr = iGroup->get_Name(&bstrName);
        RC_ASSERT(SUCCEEDED(hr));
        RC_ASSERT(bstrName != nullptr);
        std::wstring actualName(bstrName);
#ifdef _WIN32
        ::SysFreeString(bstrName);
#else
        delete[] bstrName;
#endif
        RC_ASSERT(actualName == groupDataList[i].name);

        // Verify member count
        int memberCount = 0;
        hr = iGroup->get_Count(&memberCount);
        RC_ASSERT(SUCCEEDED(hr));
        RC_ASSERT(static_cast<size_t>(memberCount) == groupDataList[i].memberUris.size());

        // Verify each member URI
        for (int j = 0; j < memberCount; ++j) {
            UCCollaborationLib::IContact* iContact = nullptr;
            hr = iGroup->get_Item(j, &iContact);
            RC_ASSERT(SUCCEEDED(hr));
            RC_ASSERT(iContact != nullptr);

            BSTR bstrUri = nullptr;
            hr = iContact->get_Uri(&bstrUri);
            RC_ASSERT(SUCCEEDED(hr));
            RC_ASSERT(bstrUri != nullptr);
            std::wstring actualUri(bstrUri);
#ifdef _WIN32
            ::SysFreeString(bstrUri);
#else
            delete[] bstrUri;
#endif
            RC_ASSERT(actualUri == groupDataList[i].memberUris[static_cast<size_t>(j)]);

            iContact->Release();
        }

        iGroup->Release();
    }

    // Cleanup
    collection->Release();
    contactManager->Release();
    PresenceProviderFactory::Instance().SetProvider(nullptr);
}