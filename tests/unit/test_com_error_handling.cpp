#include <gtest/gtest.h>
#include "com_error_handling.h"

using namespace OutlookIMPlugin;

// --- ExceptionToHResult tests ---

TEST(ExceptionToHResult, InvalidArgument) {
    std::invalid_argument ex("bad arg");
    EXPECT_EQ(ExceptionToHResult(ex), E_INVALIDARG);
}

TEST(ExceptionToHResult, OutOfRange) {
    std::out_of_range ex("out of range");
    EXPECT_EQ(ExceptionToHResult(ex), E_BOUNDS);
}

TEST(ExceptionToHResult, BadAlloc) {
    std::bad_alloc ex;
    EXPECT_EQ(ExceptionToHResult(ex), E_OUTOFMEMORY);
}

TEST(ExceptionToHResult, OtherStdException) {
    std::runtime_error ex("runtime error");
    EXPECT_EQ(ExceptionToHResult(ex), E_FAIL);
}

TEST(ExceptionToHResult, LogicError) {
    std::logic_error ex("logic error");
    EXPECT_EQ(ExceptionToHResult(ex), E_FAIL);
}

// --- HandleUnknownException tests ---

TEST(HandleUnknownException, ReturnsUnexpected) {
    EXPECT_EQ(HandleUnknownException(), E_UNEXPECTED);
}

// --- COM_TRY macros integration tests ---

static HRESULT FunctionThatThrowsInvalidArg() {
    COM_TRY_BEGIN
    throw std::invalid_argument("test invalid arg");
    return S_OK;
    COM_TRY_END(L"TestModule")
}

static HRESULT FunctionThatThrowsOutOfRange() {
    COM_TRY_BEGIN
    throw std::out_of_range("test out of range");
    return S_OK;
    COM_TRY_END(L"TestModule")
}

static HRESULT FunctionThatThrowsBadAlloc() {
    COM_TRY_BEGIN
    throw std::bad_alloc();
    return S_OK;
    COM_TRY_END(L"TestModule")
}

static HRESULT FunctionThatThrowsRuntimeError() {
    COM_TRY_BEGIN
    throw std::runtime_error("test runtime");
    return S_OK;
    COM_TRY_END(L"TestModule")
}

static HRESULT FunctionThatThrowsUnknown() {
    COM_TRY_BEGIN
    throw 42;
    return S_OK;
    COM_TRY_END(L"TestModule")
}

static HRESULT FunctionThatSucceeds() {
    COM_TRY_BEGIN
    return S_OK;
    COM_TRY_END(L"TestModule")
}

TEST(ComTryMacros, InvalidArgMapsCorrectly) {
    EXPECT_EQ(FunctionThatThrowsInvalidArg(), E_INVALIDARG);
}

TEST(ComTryMacros, OutOfRangeMapsCorrectly) {
    EXPECT_EQ(FunctionThatThrowsOutOfRange(), E_BOUNDS);
}

TEST(ComTryMacros, BadAllocMapsCorrectly) {
    EXPECT_EQ(FunctionThatThrowsBadAlloc(), E_OUTOFMEMORY);
}

TEST(ComTryMacros, RuntimeErrorMapsToEFail) {
    EXPECT_EQ(FunctionThatThrowsRuntimeError(), E_FAIL);
}

TEST(ComTryMacros, UnknownExceptionMapsToEUnexpected) {
    EXPECT_EQ(FunctionThatThrowsUnknown(), E_UNEXPECTED);
}

TEST(ComTryMacros, SuccessReturnsSOK) {
    EXPECT_EQ(FunctionThatSucceeds(), S_OK);
}
