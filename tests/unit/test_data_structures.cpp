// Unit tests for core data structures defined in presence_data.h
// Validates: Requirements 4.2, 6.1
#include <gtest/gtest.h>
#include "presence_data.h"

using namespace OutlookIMPlugin;

TEST(DataStructures, LogLevelValues) {
    EXPECT_EQ(static_cast<int>(LogLevel::Debug), 0);
    EXPECT_EQ(static_cast<int>(LogLevel::Info), 1);
    EXPECT_EQ(static_cast<int>(LogLevel::Warn), 2);
    EXPECT_EQ(static_cast<int>(LogLevel::Error), 3);
}

TEST(DataStructures, LogConfigDefaults) {
    LogConfig config;
    EXPECT_EQ(config.level, LogLevel::Info);
    EXPECT_TRUE(config.logFilePath.empty());
}

TEST(DataStructures, LogConfigCustomValues) {
    LogConfig config;
    config.level = LogLevel::Debug;
    config.logFilePath = L"C:\\logs\\plugin.log";
    EXPECT_EQ(config.level, LogLevel::Debug);
    EXPECT_EQ(config.logFilePath, L"C:\\logs\\plugin.log");
}

TEST(DataStructures, LocaleTextMapDefaults) {
    LocaleTextMap ltm;
    EXPECT_EQ(ltm.localeId, 0u);
    EXPECT_TRUE(ltm.availabilityTexts.empty());
    EXPECT_TRUE(ltm.activityTexts.empty());
}

TEST(DataStructures, LocaleTextMapPopulated) {
    LocaleTextMap ltm;
    ltm.localeId = 1033; // English
    ltm.availabilityTexts[ContactAvailability::Free] = L"Available";
    ltm.availabilityTexts[ContactAvailability::Offline] = L"Offline";
    ltm.activityTexts[ContactActivity::InACall] = L"In a call";

    EXPECT_EQ(ltm.localeId, 1033u);
    EXPECT_EQ(ltm.availabilityTexts.size(), 2u);
    EXPECT_EQ(ltm.availabilityTexts.at(ContactAvailability::Free), L"Available");
    EXPECT_EQ(ltm.activityTexts.at(ContactActivity::InACall), L"In a call");
}

TEST(DataStructures, PresenceDataDefaults) {
    PresenceData pd;
    EXPECT_EQ(pd.availability, ContactAvailability::Offline);
    EXPECT_EQ(pd.activity, ContactActivity::Offline);
    EXPECT_TRUE(pd.displayName.empty());
    EXPECT_TRUE(pd.statusText.empty());
    EXPECT_TRUE(pd.photoUrl.empty());
}

TEST(DataStructures, GroupDataDefaults) {
    GroupData gd;
    EXPECT_TRUE(gd.name.empty());
    EXPECT_TRUE(gd.memberUris.empty());
}
