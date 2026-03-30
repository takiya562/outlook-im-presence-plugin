// Smoke test to verify the build system, GTest, and interface headers compile.
#include <gtest/gtest.h>
#include "uc_collaboration_lib.h"
#include "presence_data.h"

TEST(BuildSmoke, InterfaceEnumsExist) {
    using namespace UCCollaborationLib;
    // Verify enums are accessible and have expected values
    EXPECT_EQ(static_cast<int>(ClientState::SignedIn), 2);
    EXPECT_EQ(static_cast<int>(ContactAvailability::Free), 3500);
    EXPECT_EQ(static_cast<int>(ContactAvailability::Offline), 18500);
    EXPECT_EQ(static_cast<int>(ContactActivity::Available), 0);
    EXPECT_EQ(static_cast<int>(ContactInformationType::Availability), 0);
}

TEST(BuildSmoke, PresenceDataDefaults) {
    OutlookIMPlugin::PresenceData pd;
    EXPECT_EQ(pd.availability, UCCollaborationLib::ContactAvailability::Offline);
    EXPECT_EQ(pd.activity, UCCollaborationLib::ContactActivity::Offline);
    EXPECT_TRUE(pd.displayName.empty());
}

TEST(BuildSmoke, OIFeatureFlags) {
    using namespace UCCollaborationLib;
    unsigned int features = oiFeaturePresence | oiFeatureIM;
    EXPECT_TRUE(features & oiFeaturePresence);
    EXPECT_TRUE(features & oiFeatureIM);
    EXPECT_FALSE(features & oiFeatureCall);
}
