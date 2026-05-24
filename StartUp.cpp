#include <windows.h>
#include <shellapi.h>
#include <string>
using namespace std;

int WINAPI WinMain(HINSTANCE hInstance, HINSTANCE hPrevInstance, LPSTR lpCmdLine, int nCmdShow)
{
    string dir = "D:\\startup\\*.*";
    WIN32_FIND_DATAA findData;
    HANDLE hFind = FindFirstFileA(dir.c_str(), &findData);

    if (hFind == INVALID_HANDLE_VALUE)
    {
        MessageBoxA(NULL, "Cannot open directory D:\\startup", "Error", MB_ICONERROR);
        return 1;
    }

    do
    {
        if (strcmp(findData.cFileName, ".") == 0 || strcmp(findData.cFileName, "..") == 0)
            continue;

        if (findData.dwFileAttributes & FILE_ATTRIBUTE_DIRECTORY)
            continue;
        
        string path = "D:\\startup\\" + string(findData.cFileName);
        if (path.ends_with(".disabled"))
            continue;
        else
        ShellExecuteA(NULL, "open", path.c_str(), NULL, NULL, SW_SHOW);
    } while (FindNextFileA(hFind, &findData));

    FindClose(hFind);
    return 0;
}