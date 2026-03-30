// Feature: outlook-im-presence-plugin, Property 17: COM 异常转 HRESULT
// Validates: Requirements 10.1
//
// Uses RapidCheck to simulate random exception types and verify:
// - ExceptionToHResult maps each exception type to the correct HRESULT
// - COM_TRY_BEGIN/COM_TRY_END never lets exceptions propagate to the caller
// - COM_TRY_BEGIN/COM_TRY_END returns S_OK when no exception is thrown

#include <gtest/gtest.h>
#include <rapidcheck.h>
#include <rapidcheck/gtest.h>

#include "com_error_handling.h"

#include <functional>
#include <stdexcept>
#include <string>

using namespace OutlookIMPlugin;

namespace {

// Exception type identifiers used for random selection
enum class ExceptionKind : int {
    InvalidArgument = 0,
    OutOfRange      = 1,
    BadAlloc        = 2,
    RuntimeError    = 3,
    LogicError      = 4,
    COUNT           = 5
};

// Expected HRESULT for each exception kind
HRESULT ExpectedHResult(ExceptionKind kind) {
    switch (kind) {
        case ExceptionKind::InvalidArgument: return E_INVALIDARG;
        case ExceptionKind::OutOfRange:      return E_BOUNDS;
        case ExceptionKind::BadAlloc:        return E_OUTOFMEMORY;
        case ExceptionKind::RuntimeError:    return E_FAIL;
        case ExceptionKind::LogicError:      return E_FAIL;
        default:                             return E_FAIL;
    }
}

// Throw the exception corresponding to the given kind
void ThrowByKind(ExceptionKind kind, const std::string& msg) {
    switch (kind) {
        case ExceptionKind::InvalidArgument: throw std::invalid_argument(msg);
        case ExceptionKind::OutOfRange:      throw std::out_of_range(msg);
        case ExceptionKind::BadAlloc:        throw std::bad_alloc();
        case ExceptionKind::RuntimeError:    throw std::runtime_error(msg);
        case ExceptionKind::LogicError:      throw std::logic_error(msg);
        default:                             throw std::runtime_error(msg);
    }
}

// Helper: wrap a throwing lambda with COM_TRY_BEGIN/COM_TRY_END and return the HRESULT
HRESULT InvokeWithComTry(std::function<void()> body) {
    COM_TRY_BEGIN
    body();
    return S_OK;
    COM_TRY_END(L"PropertyTest")
}

} // anonymous namespace

// Property 17a: For any randomly selected exception type from the known set,
// ExceptionToHResult returns the correct HRESULT.
RC_GTEST_PROP(ComExceptionToHResult,
              MapsKnownExceptionTypesCorrectly,
              ()) {
    int kindInt = *rc::gen::inRange(0, static_cast<int>(ExceptionKind::COUNT));
    auto kind = static_cast<ExceptionKind>(kindInt);

    // Generate a random message string for the exception
    auto msg = *rc::gen::nonEmpty(rc::gen::container<std::string>(rc::gen::inRange('a', 'z')));

    HRESULT expected = ExpectedHResult(kind);

    // Create the exception and test ExceptionToHResult directly
    try {
        ThrowByKind(kind, msg);
    } catch (const std::exception& ex) {
        HRESULT actual = ExceptionToHResult(ex);
        RC_ASSERT(actual == expected);
    }
}

// Property 17b: For any COM method wrapped with COM_TRY_BEGIN/COM_TRY_END,
// exceptions from the known set never propagate — always returns an HRESULT.
RC_GTEST_PROP(ComExceptionToHResult,
              ComTryNeverPropagatesKnownExceptions,
              ()) {
    int kindInt = *rc::gen::inRange(0, static_cast<int>(ExceptionKind::COUNT));
    auto kind = static_cast<ExceptionKind>(kindInt);
    auto msg = *rc::gen::nonEmpty(rc::gen::container<std::string>(rc::gen::inRange('a', 'z')));

    // This must NOT throw — the macro catches everything
    HRESULT hr = InvokeWithComTry([&]() { ThrowByKind(kind, msg); });

    // The returned HRESULT must be a failure code matching the exception type
    RC_ASSERT(FAILED(hr));
    RC_ASSERT(hr == ExpectedHResult(kind));
}

// Property 17c: Unknown (non-std::exception) exceptions are also caught by
// COM_TRY_BEGIN/COM_TRY_END and mapped to E_UNEXPECTED.
RC_GTEST_PROP(ComExceptionToHResult,
              ComTryNeverPropagatesUnknownExceptions,
              ()) {
    // Generate a random integer to throw as a non-std::exception
    auto value = *rc::gen::arbitrary<int>();

    HRESULT hr = InvokeWithComTry([&]() { throw value; });

    RC_ASSERT(FAILED(hr));
    RC_ASSERT(hr == E_UNEXPECTED);
}

// Property 17d: For any COM method that does NOT throw,
// COM_TRY_BEGIN/COM_TRY_END returns S_OK.
RC_GTEST_PROP(ComExceptionToHResult,
              ComTryReturnsSOKWhenNoException,
              ()) {
    // Generate a random value to "compute" inside the try block (no-op)
    auto value = *rc::gen::arbitrary<int>();

    HRESULT hr = InvokeWithComTry([&]() {
        // Simulate some work that doesn't throw
        volatile int sink = value * 2;
        (void)sink;
    });

    RC_ASSERT(hr == S_OK);
}
