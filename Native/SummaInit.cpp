#include "PIHeaders.h"
#include "ClrHost.h"
#include <windows.h>
#include <string>


static AVToolBar summaTools = NULL;
static AVToolButton settingsButton = NULL, runButton = NULL;
static AVMenu summaMenu = NULL;
static HICON settingsCenterIcon = NULL, runCenterIcon = NULL;
static AVIcon summaCenterIcon = NULL;
static HBITMAP settingsBitmap = NULL, runBitmap = NULL;
static HBITMAP settingsMenuBitmap = NULL, runMenuBitmap = NULL;
static AVMenuItem settingsItem = NULL, runItem = NULL;
static AVExecuteProc settingsProc = NULL, runProc = NULL;

// Каталог самого модуля нужен для поиска helper независимо от рабочего каталога Acrobat.
static std::wstring ModuleDirectory() {
    HMODULE module = NULL;
    if (!GetModuleHandleExW(GET_MODULE_HANDLE_EX_FLAG_FROM_ADDRESS |
          GET_MODULE_HANDLE_EX_FLAG_UNCHANGED_REFCOUNT,
          reinterpret_cast<LPCWSTR>(&ModuleDirectory), &module)) return L"";
    wchar_t path[32768] = {};
    DWORD length = GetModuleFileNameW(module, path, 32768);
    if (!length || length >= 32768) return L"";
    std::wstring result(path, length);
    return result.substr(0, result.find_last_of(L"\\/"));
}
// Вызываем managed-библиотеку в рабочем потоке. SDK Acrobat остаётся в UI-потоке.
static HANDLE LaunchHelper(const std::wstring& command) {
    return StartSummaManaged(ModuleDirectory() + L"\\SummaSupport\\SummaBarcodeCreater.dll", command);
}
ACCB1 void ACCB2 SettingsCommand(void*) {
    HANDLE process = LaunchHelper(L"settings");
    if (process) CloseHandle(process);
}
// Преобразуем путь Acrobat в строку Windows в формате Unicode.
static std::wstring DocumentPath(PDDoc pdDoc) {
    ASFile file = PDDocGetFile(pdDoc);
    if (!file) return L"";
    ASFileSys fs = ASFileGetFileSys(file);
    ASPathName path = ASFileAcquirePathName(file);
    ASPlatformPath platformPath = NULL;
    std::wstring filename;
    if (path && ASFileSysAcquirePlatformPath(fs, path, ASAtomFromString("WinUnicodePath"), &platformPath) == 0 && platformPath) {
        const wchar_t* p = reinterpret_cast<const wchar_t*>(ASPlatformPathGetCstringPtr(platformPath));
        if (p) filename = p;
        ASFileSysReleasePlatformPath(fs, platformPath);
    }
    if (path) ASFileSysReleasePath(fs, path);
    return filename;
}
static std::wstring DisplayName(AVDoc doc) {
    ASText title = ASTextNew();
    std::wstring name;
    if (AVDocGetDisplayTitle(doc, title)) {
        const ASUTF16Val* text = ASTextGetUnicode(title);
        if (text) name = reinterpret_cast<const wchar_t*>(text);
    }
    ASTextDestroy(title);
    if (name.empty()) name = L"Безымянный";
    for (wchar_t& ch : name) if (ch < 32 || ch == 0x5c || ch == 0x7c || ch == 0x2f || ch == 0x3a || ch == 0x3c || ch == 0x3e || ch == 0x22 || ch == 0x3f || ch == 0x2a) ch = L'_';
    return name;
}

// Save a copy of the in-memory document so unsaved edits are included.
static bool SaveSnapshot(PDDoc doc, const std::wstring& filename) {
    ASFileSys fs = ASGetDefaultUnicodeFileSys();
    ASPathName path = NULL;
    volatile bool saved = false;
    DURING
        path = ASFileSysCreatePathName(fs, ASAtomFromString("WinUnicodePath"), filename.c_str(), NULL);
        if (path) {
            PDDocSave(doc, static_cast<PDSaveFlags>(PDSaveFull | PDSaveCopy), path, fs, NULL, NULL);
            saved = true;
        }
    HANDLER
    END_HANDLER
    if (path) ASFileSysReleasePath(fs, path);
    return saved;
}
// Состояние одного фонового задания. Таймер проверяет завершение helper без блокировки интерфейса.
static HANDLE jobProcess = NULL;
static UINT_PTR jobTimer = 0;
static PDDoc jobDoc = NULL;
static PDPageNumber jobPage = 0;
static std::wstring jobPath, resultFile, snapshotFile;
static bool jobInitiallyModified = false;
static void StopPolling() {
    if (jobTimer) { KillTimer(NULL, jobTimer); jobTimer = 0; }
    bool finished = !jobProcess || WaitForSingleObject(jobProcess, 0) == WAIT_OBJECT_0;
    if (jobProcess) { CloseHandle(jobProcess); jobProcess = NULL; }
    if (finished) {
        if (!resultFile.empty()) DeleteFileW(resultFile.c_str());
        if (!snapshotFile.empty()) DeleteFileW(snapshotFile.c_str());
    }
    resultFile.clear();
    snapshotFile.clear();
}
// Helper записывает путь к подготовленному PDF в файл результата в UTF-16.
static std::wstring ReadResultPath() {
    HANDLE file = CreateFileW(resultFile.c_str(), GENERIC_READ, FILE_SHARE_READ, NULL, OPEN_EXISTING, 0, NULL);
    if (file == INVALID_HANDLE_VALUE) return L"";
    wchar_t buffer[32768] = {};
    DWORD bytes = 0;
    BOOL ok = ReadFile(file, buffer, sizeof(buffer)-sizeof(wchar_t), &bytes, NULL);
    CloseHandle(file);
    if (!ok || bytes < 4 || bytes % 2) return L"";
    return std::wstring(buffer + (buffer[0] == 0xfeff ? 1 : 0));
}
// Acrobat SDK calls must run on the Acrobat UI thread.
// Вставляем подготовленную страницу и удаляем исходную. При ошибке удаляем вставленную копию.
static bool ReplacePage(PDDoc target, PDPageNumber page, const wchar_t* filename) {
    ASFileSys fs = ASGetDefaultUnicodeFileSys();
    ASPathName path = NULL;
    PDDoc source = NULL;
    volatile bool inserted = false, replaced = false;
    DURING
        path = ASFileSysCreatePathName(fs, ASAtomFromString("WinUnicodePath"), filename, NULL);
        if (path) source = PDDocOpen(path, fs, NULL, false);
        if (source && PDDocGetNumPages(source) == 1) {
            PDDocInsertPages(target, page, source, 0, 1, 0, NULL, NULL, NULL, NULL);
            inserted = true;
            PDDocDeletePages(target, page, page, NULL, NULL);
            replaced = true;
        }
    HANDLER
    END_HANDLER
    if (inserted && !replaced) {
        DURING
            PDDocDeletePages(target, page+1, page+1, NULL, NULL);
        HANDLER
        END_HANDLER
    }
    if (source) PDDocClose(source);
    if (path) ASFileSysReleasePath(fs, path);
    return replaced;
}
// Таймер работает в потоке Acrobat. Перед заменой проверяем, что документ и страница ещё подходят.
static void CALLBACK PollJob(HWND, UINT, UINT_PTR, DWORD) {
    if (!jobProcess || WaitForSingleObject(jobProcess, 0) != WAIT_OBJECT_0) return;
    DWORD exitCode = 1;
    GetExitCodeThread(jobProcess, &exitCode);
    std::wstring output = exitCode == 0 ? ReadResultPath() : L"";
    StopPolling();
    if (output.empty()) return;
    AVDoc avDoc = AVAppGetActiveDoc();
    PDDoc doc = avDoc ? AVDocGetPDDoc(avDoc) : NULL;
    bool same = doc && doc == jobDoc && _wcsicmp(DocumentPath(doc).c_str(), jobPath.c_str()) == 0
        && (jobInitiallyModified || !(PDDocGetFlags(doc) & (PDDocNeedsSave | PDDocIsModified)))
        && jobPage >= 0 && jobPage < PDDocGetNumPages(doc);
    if (same) {
        PDPage page = PDDocAcquirePage(doc, jobPage);
        same = page && PDPageGetNumAnnots(page) == 0;
        if (page) PDPageRelease(page);
    }
    if (same && ReplacePage(doc, jobPage, output.c_str())) {
        AVPageView view = AVDocGetPageView(avDoc);
        if (view) { AVPageViewGoTo(view, jobPage); AVPageViewDrawNow(view); }
        DeleteFileW(output.c_str());
        MessageBoxW(NULL, L"Метки добавлены в активный документ. Сохраните PDF в Acrobat.", L"Summa", MB_OK | MB_ICONINFORMATION);
    } else {
        std::wstring message = L"Не удалось применить результат к исходной странице. Подготовленный PDF сохранён:\n" + output;
        MessageBoxW(NULL, message.c_str(), L"Summa", MB_OK | MB_ICONWARNING);
    }
}
// Страницы с аннотациями не заменяем, чтобы их не потерять.
ACCB1 void ACCB2 RunCommand(void*) {
    if (jobProcess) return;
    AVDoc avDoc = AVAppGetActiveDoc();
    if (!avDoc) {
        MessageBoxW(NULL, L"No active PDF document.", L"Summa", MB_OK | MB_ICONWARNING);
        return;
    }
    PDDoc pdDoc = AVDocGetPDDoc(avDoc);
    AVPageView view = AVDocGetPageView(avDoc);
    if (!pdDoc || !view) return;
    std::wstring filename = DocumentPath(pdDoc);
    std::wstring title = DisplayName(avDoc);
    jobInitiallyModified = filename.empty() || (PDDocGetFlags(pdDoc) & (PDDocNeedsSave | PDDocIsModified));
    PDPageNumber page = AVPageViewGetPageNum(view);
    PDPage current = PDDocAcquirePage(pdDoc, page);
    bool hasAnnotations = !current || PDPageGetNumAnnots(current) != 0;
    if (current) PDPageRelease(current);
    if (hasAnnotations) {
        MessageBoxW(NULL, L"На странице есть аннотации или ссылки. Замена страницы могла бы их удалить.", L"Summa", MB_OK | MB_ICONWARNING);
        return;
    }
    wchar_t tempDir[MAX_PATH] = {}, tempFile[MAX_PATH] = {};
    if (!GetTempPathW(MAX_PATH, tempDir) || !GetTempFileNameW(tempDir, L"sum", 0, tempFile)) return;
    if (jobInitiallyModified) {
        snapshotFile = std::wstring(tempFile) + L".pdf";
        DeleteFileW(tempFile);
        if (!SaveSnapshot(pdDoc, snapshotFile)) { StopPolling(); return; }
    }
    resultFile = tempFile;
    jobDoc = pdDoc; jobPage = page; jobPath = filename;
    jobProcess = LaunchHelper(L"run|" + (snapshotFile.empty() ? filename : snapshotFile) + L"|" + std::to_wstring(page) + L"|" + resultFile + L"|" + title);
    if (!jobProcess) { StopPolling(); return; }
    jobTimer = SetTimer(NULL, 0, 500, PollJob);
    if (!jobTimer) StopPolling();
}
// Создаём значок Windows из bitmap для интерфейса инструментов.
static HICON CreateToolsCenterIcon(HBITMAP bitmap) {
    BITMAP dimensions = {};
    if (!bitmap || !GetObjectW(bitmap, sizeof(dimensions), &dimensions)) return NULL;
    if (dimensions.bmWidth > 128 || dimensions.bmHeight > 128) return NULL;
    BYTE maskBits[4096] = {};
    HBITMAP mask = CreateBitmap(dimensions.bmWidth, dimensions.bmHeight, 1, 1, maskBits);
    if (!mask) return NULL;
    ICONINFO info = {};
    info.fIcon = TRUE;
    info.hbmMask = mask;
    info.hbmColor = bitmap;
    HICON icon = CreateIconIndirect(&info);
    DeleteObject(mask);
    return icon;
}
// Значок группы Summa хранится в ресурсе PDFICONS. Acrobat преобразует PDF в AVIcon.
static void LoadSummaCenterIcon() {
    HMODULE module = NULL;
    GetModuleHandleExW(GET_MODULE_HANDLE_EX_FLAG_FROM_ADDRESS | GET_MODULE_HANDLE_EX_FLAG_UNCHANGED_REFCOUNT,
        reinterpret_cast<LPCWSTR>(&ModuleDirectory), &module);
    HRSRC resource = FindResourceW(module, MAKEINTRESOURCEW(103), L"PDFICONS");
    if (!resource) return;
    HGLOBAL data = LoadResource(module, resource);
    const void* bytes = data ? LockResource(data) : NULL;
    DWORD size = SizeofResource(module, resource);
    if (!bytes || !size) return;
    ASFileSys fs = ASGetRamFileSys();
    ASPathName path = NULL;
    ASFile file = NULL;
    PDDoc doc = NULL;
    DURING
        path = ASFileSysGetTempPathName(fs, NULL);
        if (path) ASFileSysOpenFile(fs, path, ASFILE_WRITE | ASFILE_CREATE, &file);
        if (file) {
            ASFileWrite(file, static_cast<const char*>(bytes), size);
            ASFileClose(file);
            file = NULL;
            ASFileSysOpenFile(fs, path, ASFILE_READ, &file);
        }
        if (file) {
            doc = PDDocOpenFromASFile(file, NULL, false);
            if (doc) summaCenterIcon = AVIconCreateFromPDF(doc, 0, 24, 24);
        }
    HANDLER
    END_HANDLER
    if (doc) PDDocClose(doc);
    else if (file) ASFileClose(file);
    if (path) ASFileSysReleasePath(fs, path);
}
// Windows wchar_t contains UTF-16 code units. Use ASText for all visible Unicode text.
static ASText MakeUiText(const wchar_t* text) {
    return ASTextFromUnicode(reinterpret_cast<const ASUTF16Val*>(text), kUTF16HostEndian);
}
static void SetLabel(AVToolButton button, const wchar_t* text) {
    ASText label = MakeUiText(text);
    AVToolButtonSetLabelText(button, label, kAVButtonPriorityOnNormal);
    ASTextDestroy(label);
}
static void SetHelpText(AVToolButton button, const wchar_t* text) {
    ASText help = MakeUiText(text);
    AVToolButtonSetHelpTextWithASText(button, help);
    ASTextDestroy(help);
}
ACCB1 ASBool ACCB2 PluginExportHFTs(void) { return true; }
ACCB1 ASBool ACCB2 PluginImportReplaceAndRegister(void) { return true; }
// Регистрируем меню, панель инструментов и обработчики обеих команд.
ACCB1 ASBool ACCB2 PluginInit(void) {
    settingsProc = ASCallbackCreateProto(AVExecuteProc, &SettingsCommand);
    runProc = ASCallbackCreateProto(AVExecuteProc, &RunCommand);
    AVMenubar bar = AVAppGetMenubar();
    summaMenu = AVMenuNew("SummaBarcodeCreater", "SummaBarcodeCreater:Menu", gExtensionID);
    if (summaMenu) {
        ASText settingsTitle = MakeUiText(L"Настройки");
        ASText runTitle = MakeUiText(L"Добавить баркоды и создать файл резки");
        settingsItem = AVMenuItemNewWithASText(settingsTitle, "SummaBarcodeCreater:Settings", NULL, false, NO_SHORTCUT, 0, NULL, gExtensionID);
        runItem = AVMenuItemNewWithASText(runTitle, "SummaBarcodeCreater:Run", NULL, false, NO_SHORTCUT, 0, NULL, gExtensionID);
        ASTextDestroy(settingsTitle);
        ASTextDestroy(runTitle);
        if (settingsItem && runItem) {
            AVMenuItemSetExecuteProc(settingsItem, settingsProc, NULL);
            AVMenuItemSetExecuteProc(runItem, runProc, NULL);
            AVMenuAddMenuItem(summaMenu, settingsItem, APPEND_MENUITEM);
            AVMenuAddMenuItem(summaMenu, runItem, APPEND_MENUITEM);
            AVMenubarAddMenu(bar, summaMenu, APPEND_MENU);
        }
    }
    HMODULE module = NULL;
    GetModuleHandleExW(GET_MODULE_HANDLE_EX_FLAG_FROM_ADDRESS | GET_MODULE_HANDLE_EX_FLAG_UNCHANGED_REFCOUNT,
        reinterpret_cast<LPCWSTR>(&ModuleDirectory), &module);
    settingsBitmap = LoadBitmapW(module, MAKEINTRESOURCEW(101));
    runBitmap = LoadBitmapW(module, MAKEINTRESOURCEW(102));
    settingsMenuBitmap = (HBITMAP)CopyImage(settingsBitmap, IMAGE_BITMAP, 24, 24, LR_CREATEDIBSECTION);
    runMenuBitmap = (HBITMAP)CopyImage(runBitmap, IMAGE_BITMAP, 24, 24, LR_CREATEDIBSECTION);
    settingsCenterIcon = CreateToolsCenterIcon(settingsBitmap);
    runCenterIcon = CreateToolsCenterIcon(runBitmap);
    summaTools = AVToolBarNew("SummaBarcodeCreater:Tools", "SummaBarcodeCreater");
    LoadSummaCenterIcon();
    AVToolBarPositionRec position = {};
    position.size = sizeof(position);
    position.inDoc = true;
    position.dockPosition = kAVToolBarDockTop;
    position.stackNum = 1;
    position.offset = ASMAXInt32;
    position.order = ASMAXInt32;
    position.layout = kAVToolBarHorizontal;
    if (summaTools) {
        if (summaCenterIcon) AVToolBarSetIcon(summaTools, summaCenterIcon, NULL);
        settingsButton = AVToolButtonNew(ASAtomFromString("SummaBarcodeCreater:SettingsButton"), (AVIcon)settingsBitmap, false, false);
        if (settingsButton) {
            if (settingsMenuBitmap) AVToolButtonSetMenuIcon(settingsButton, (AVIcon)settingsMenuBitmap);
            AVToolButtonSetExecuteProc(settingsButton, settingsProc, NULL);
            SetHelpText(settingsButton, L"Настройки");
            SetLabel(settingsButton, L"Настройки плагина");
            AVToolBarAddButton(summaTools, settingsButton, false, NULL);
        }
        runButton = AVToolButtonNew(ASAtomFromString("SummaBarcodeCreater:RunButton"), (AVIcon)runBitmap, false, false);
        if (runButton) {
            if (runMenuBitmap) AVToolButtonSetMenuIcon(runButton, (AVIcon)runMenuBitmap);
            AVToolButtonSetExecuteProc(runButton, runProc, NULL);
            SetHelpText(runButton, L"Добавить метки OPOS, баркоды и сохранить файлы резки");
            SetLabel(runButton, L"Добавить баркоды");
            AVToolBarAddButton(summaTools, runButton, false, NULL);
        }
        AVAppRegisterToolBarPosition("SummaBarcodeCreater:Tools", false, &position);
        AVToolBarUpdateButtonStates(summaTools);
    }
    return true;
}
// Освобождаем объекты интерфейса, обработчики и ресурсы Windows при выгрузке.
ACCB1 ASBool ACCB2 PluginUnload(void) {
    StopPolling();
    if (settingsButton) { AVToolButtonRemove(settingsButton); AVToolButtonDestroy(settingsButton); }
    if (runButton) { AVToolButtonRemove(runButton); AVToolButtonDestroy(runButton); }
    if (summaMenu) { AVMenuRemove(summaMenu); AVMenuRelease(summaMenu); }
    if (settingsItem) AVMenuItemRelease(settingsItem);
    if (runItem) AVMenuItemRelease(runItem);
    if (settingsCenterIcon) DestroyIcon(settingsCenterIcon);
    if (runCenterIcon) DestroyIcon(runCenterIcon);
    if (settingsMenuBitmap) DeleteObject(settingsMenuBitmap);
    if (runMenuBitmap) DeleteObject(runMenuBitmap);
    if (settingsBitmap) DeleteObject(settingsBitmap);
    if (runBitmap) DeleteObject(runBitmap);
    if (settingsProc) ASCallbackDestroy(settingsProc);
    if (runProc) ASCallbackDestroy(runProc);
    return true;
}
ASAtom GetExtensionName(void) { return ASAtomFromString("SMMA_Summa"); }


// Точка входа SDK: передаём Acrobat функции жизненного цикла плагина.
extern "C" ACCB1 ASBool ACCB2 PIHandshake(ASUns32 version, void* data) {
    if (version != HANDSHAKE_V0200 || !data) return false;
    PIHandshakeData_V0200* hs = static_cast<PIHandshakeData_V0200*>(data);
    hs->extensionName = GetExtensionName();
    hs->exportHFTsCallback = (void*)ASCallbackCreateProto(PIExportHFTsProcType, &PluginExportHFTs);
    hs->importReplaceAndRegisterCallback = (void*)ASCallbackCreateProto(PIImportReplaceAndRegisterProcType, &PluginImportReplaceAndRegister);
    hs->initCallback = (void*)ASCallbackCreateProto(PIInitProcType, &PluginInit);
    hs->unloadCallback = (void*)ASCallbackCreateProto(PIUnloadProcType, &PluginUnload);
    return true;
}


