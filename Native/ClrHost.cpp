#include "ClrHost.h"
#include <metahost.h>
#include <mscoree.h>
#include <memory>
#pragma comment(lib, "mscoree.lib")
#pragma comment(lib, "ole32.lib")

namespace {
struct Invocation {
    std::wstring assembly;
    std::wstring command;
    HMODULE module;
};

DWORD WINAPI InvokeManaged(void* state) {
    std::unique_ptr<Invocation> call(static_cast<Invocation*>(state));
    HMODULE module = call->module;
    DWORD result = 1;
    HRESULT initialized = CoInitializeEx(nullptr, COINIT_MULTITHREADED);
    ICLRMetaHost* meta = nullptr;
    ICLRRuntimeInfo* runtime = nullptr;
    ICLRRuntimeHost* host = nullptr;
    HRESULT hr = CLRCreateInstance(CLSID_CLRMetaHost, IID_ICLRMetaHost, reinterpret_cast<void**>(&meta));
    if (SUCCEEDED(hr)) hr = meta->GetRuntime(L"v4.0.30319", IID_ICLRRuntimeInfo, reinterpret_cast<void**>(&runtime));
    if (SUCCEEDED(hr)) hr = runtime->GetInterface(CLSID_CLRRuntimeHost, IID_ICLRRuntimeHost, reinterpret_cast<void**>(&host));
    if (SUCCEEDED(hr)) hr = host->Start();
    DWORD managedResult = 1;
    if (SUCCEEDED(hr)) hr = host->ExecuteInDefaultAppDomain(call->assembly.c_str(),
        L"SummaBarcodeCreater.AcrobatEntry", L"Invoke", call->command.c_str(), &managedResult);
    if (SUCCEEDED(hr)) result = static_cast<DWORD>(managedResult);
    else {
        wchar_t message[160];
        swprintf_s(message, L"Не удалось вызвать библиотеку Summa (.NET Framework), HRESULT 0x%08lX.", hr);
        MessageBoxW(nullptr, message, L"Summa", MB_OK | MB_ICONWARNING);
    }
    if (host) host->Release();
    if (runtime) runtime->Release();
    if (meta) meta->Release();
    if (SUCCEEDED(initialized)) CoUninitialize();
    call.reset();
    // Keep the native module loaded until this worker has finished.
    FreeLibraryAndExitThread(module, result);
}
}

HANDLE StartSummaManaged(const std::wstring& assembly, const std::wstring& command) {
    HMODULE module = nullptr;
    if (!GetModuleHandleExW(GET_MODULE_HANDLE_EX_FLAG_FROM_ADDRESS,
        reinterpret_cast<LPCWSTR>(&InvokeManaged), &module)) return nullptr;
    auto call = std::make_unique<Invocation>();
    call->assembly = assembly;
    call->command = command;
    call->module = module;
    HANDLE thread = CreateThread(nullptr, 0, InvokeManaged, call.get(), 0, nullptr);
    if (!thread) { FreeLibrary(module); return nullptr; }
    call.release();
    return thread;
}