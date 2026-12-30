#pragma once
#include <windows.h>
#include <string>

// Returns a thread handle. The thread exit code is the managed return value.
HANDLE StartSummaManaged(const std::wstring& assembly, const std::wstring& command);