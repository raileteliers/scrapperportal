#include <windows.h>
#include <wchar.h>

int WINAPI wWinMain(HINSTANCE instance, HINSTANCE previous, PWSTR args, int show) {
    wchar_t folder[MAX_PATH], python[MAX_PATH];
    DWORD size = GetModuleFileNameW(NULL, folder, MAX_PATH);
    if (!size || size >= MAX_PATH) goto error;
    wchar_t *name = wcsrchr(folder, L'\\');
    if (!name) goto error;
    *name = L'\0';
    if (wcscat_s(folder, MAX_PATH, L"\\archivos") ||
        wcscpy_s(python, MAX_PATH, folder) ||
        wcscat_s(python, MAX_PATH, L"\\pythonw.exe")) goto error;

    STARTUPINFOW startup = { .cb = sizeof(STARTUPINFOW) };
    PROCESS_INFORMATION child = {0};
    wchar_t command[] = L"pythonw.exe -B -X utf8 interfaz.py";
    if (!CreateProcessW(python, command, NULL, NULL, FALSE, 0, NULL, folder,
                        &startup, &child)) goto error;
    CloseHandle(child.hThread);
    WaitForSingleObject(child.hProcess, INFINITE);
    DWORD code = 1;
    GetExitCodeProcess(child.hProcess, &code);
    CloseHandle(child.hProcess);
    if (code == 0) return 0;
error:
    MessageBoxW(NULL, L"Extrae todo el ZIP en una carpeta de Documentos. "
                L"Deja Buscar propiedades.exe junto a la carpeta archivos y vuelve a abrirlo.",
                L"No se pudo abrir Buscar propiedades", MB_OK | MB_ICONWARNING);
    return 1;
}
