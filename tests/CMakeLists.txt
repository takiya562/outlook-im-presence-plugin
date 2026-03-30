# ── Test directories ────────────────────────────────────────────────────────
include_directories(${CMAKE_SOURCE_DIR}/include)
include_directories(${CMAKE_CURRENT_SOURCE_DIR}/mocks)
include_directories(${CMAKE_CURRENT_SOURCE_DIR}/generators)

# ── Unit tests ─────────────────────────────────────────────────────────────
file(GLOB UNIT_TEST_SOURCES unit/*.cpp)
if(UNIT_TEST_SOURCES)
    add_executable(unit_tests ${UNIT_TEST_SOURCES})
    target_link_libraries(unit_tests
        GTest::gtest_main
        GTest::gmock
    )
    if(TARGET plugin_core)
        target_link_libraries(unit_tests plugin_core)
    endif()
    include(GoogleTest)
    gtest_discover_tests(unit_tests)
endif()

# ── Property-based tests (RapidCheck) ──────────────────────────────────────
file(GLOB PROPERTY_TEST_SOURCES property/*.cpp)
if(PROPERTY_TEST_SOURCES)
    add_executable(property_tests ${PROPERTY_TEST_SOURCES})
    target_link_libraries(property_tests
        GTest::gtest_main
        GTest::gmock
        rapidcheck
        rapidcheck_gtest
    )
    target_include_directories(property_tests PRIVATE
        ${rapidcheck_SOURCE_DIR}/extras/gtest/include
        ${CMAKE_SOURCE_DIR}/src
    )
    if(TARGET plugin_core)
        target_link_libraries(property_tests plugin_core)
    endif()
    include(GoogleTest)
    gtest_discover_tests(property_tests)
endif()
