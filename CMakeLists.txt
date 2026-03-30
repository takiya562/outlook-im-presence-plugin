cmake_minimum_required(VERSION 3.20)
set(CMAKE_POLICY_VERSION_MINIMUM 3.5 CACHE STRING "" FORCE)
project(OutlookIMPresencePlugin LANGUAGES CXX)

set(CMAKE_CXX_STANDARD 17)
set(CMAKE_CXX_STANDARD_REQUIRED ON)

# Windows-specific settings
if(WIN32)
    add_definitions(-DUNICODE -D_UNICODE -DWIN32_LEAN_AND_MEAN -DNOMINMAX)
endif()

# ── FetchContent dependencies ──────────────────────────────────────────────
include(FetchContent)

# Google Test — use release-1.12.1 for broader compatibility
FetchContent_Declare(
    googletest
    GIT_REPOSITORY https://github.com/google/googletest.git
    GIT_TAG        release-1.12.1
)
set(gtest_force_shared_crt ON CACHE BOOL "" FORCE)

# MinGW win32 thread model lacks std::mutex/std::condition_variable.
# Provide thin wrappers using Windows primitives so that Google Test,
# RapidCheck, and our own code can compile.
if(MINGW)
    include(CheckCXXSourceCompiles)
    set(CMAKE_REQUIRED_FLAGS "-std=c++17")
    check_cxx_source_compiles("
        #include <mutex>
        int main() { std::mutex m; return 0; }
    " HAS_STD_MUTEX)
    if(NOT HAS_STD_MUTEX)
        message(STATUS "MinGW win32 thread model detected — injecting threading shims")
        add_definitions(-D_WIN32_WINNT=0x0600)
        # Put our shim headers BEFORE the system include path so that
        # #include <mutex> and #include <condition_variable> resolve to our wrappers.
        include_directories(BEFORE SYSTEM ${CMAKE_SOURCE_DIR}/compat)
    endif()
endif()

FetchContent_MakeAvailable(googletest)

# RapidCheck
FetchContent_Declare(
    rapidcheck
    GIT_REPOSITORY https://github.com/emil-e/rapidcheck.git
    GIT_TAG        master
)
set(RC_ENABLE_GTEST ON CACHE BOOL "Enable RapidCheck GTest integration" FORCE)
FetchContent_MakeAvailable(rapidcheck)

# ── Include directories ────────────────────────────────────────────────────
include_directories(${CMAKE_SOURCE_DIR}/include)

# ── Source library (core plugin logic, no WinMain) ─────────────────────────
file(GLOB_RECURSE PLUGIN_SOURCES src/*.cpp)
# Exclude WinMain entry point from the static library — it belongs to the
# executable target (configured in Task 17).
list(FILTER PLUGIN_SOURCES EXCLUDE REGEX "src/main\\.cpp$")
if(PLUGIN_SOURCES)
    add_library(plugin_core STATIC ${PLUGIN_SOURCES})
    target_include_directories(plugin_core PUBLIC ${CMAKE_SOURCE_DIR}/include)
    if(WIN32)
        target_link_libraries(plugin_core PUBLIC ole32 oleaut32 advapi32)
    endif()
endif()

# ── Windows COM server executable ──────────────────────────────────────────
# The out-of-process COM server entry point (WinMain in src/main.cpp).
# Only built on Windows; excluded from plugin_core to keep the library testable.
if(WIN32 AND TARGET plugin_core)
    add_executable(OutlookIMPresencePlugin WIN32 src/main.cpp)
    target_link_libraries(OutlookIMPresencePlugin plugin_core)
endif()

# ── Tests ──────────────────────────────────────────────────────────────────
enable_testing()
add_subdirectory(tests)
