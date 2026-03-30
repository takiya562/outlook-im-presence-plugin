// Smoke test to verify RapidCheck integration with GTest.
#include <gtest/gtest.h>
#include <rapidcheck.h>
#include <rapidcheck/gtest.h>
#include "uc_collaboration_lib.h"

RC_GTEST_PROP(BuildSmokeRC, ContactAvailabilityValuesArePositive, ()) {
    // Pick a random availability value from the valid set
    const int values[] = {3500, 4500, 6500, 7500, 9500, 12500, 15500, 18500};
    auto idx = *rc::gen::inRange<size_t>(0, 8);
    auto avail = static_cast<UCCollaborationLib::ContactAvailability>(values[idx]);
    RC_ASSERT(static_cast<int>(avail) > 0);
}

RC_GTEST_PROP(BuildSmokeRC, ClientStateValuesInRange, ()) {
    auto val = *rc::gen::inRange(0, 4);
    auto state = static_cast<UCCollaborationLib::ClientState>(val);
    RC_ASSERT(static_cast<int>(state) >= 0);
    RC_ASSERT(static_cast<int>(state) <= 3);
}
