#define NOMINMAX
#include <iostream>
#include <fstream>
#include <iomanip>
#include <sstream>
#include <string>
#include <vector>
#include <stdexcept>
#include <windows.h>
#include <shellapi.h>
#include <conio.h>
#include <cstdlib>
#include <ctime>
#include <algorithm>
#include <cctype>
#include <mutex>
#include <condition_variable>
#include <deque>
#include <thread>
#include <xlsxwriter.h>

#pragma comment(lib, "user32.lib")
#pragma comment(lib, "gdi32.lib")

std::mutex mtx;
std::condition_variable keyReady;
std::deque<int> keys;
std::string screenText;
HWND mainWin, outBox;

// Collects everything your code prints with cout
struct ScreenBuffer : std::streambuf
{
    int overflow(int c) override
    {
        std::lock_guard<std::mutex> g(mtx);
        if (c == '\b') { if (!screenText.empty()) screenText.pop_back(); }
        else if (c == '\n') screenText += "\r\n";
        else if (c != EOF) screenText += (char)c;
        return 0;
    }
};

// Used by your code in place of _getch()
int guiGetch()
{
    PostMessageA(mainWin, WM_APP, 0, 0);          // show the latest output
    std::unique_lock<std::mutex> g(mtx);
    keyReady.wait(g, [] { return !keys.empty(); });
    int k = keys.front();
    keys.pop_front();
    return k;
}

// Used by your code in place of system("cls")
void guiCls()
{
    std::lock_guard<std::mutex> g(mtx);
    screenText.clear();
}

#define _getch guiGetch
#define system(command) guiCls()
#define SetConsoleTextAttribute(handle, color) ((void)0)
#define main consoleMain
#include "Carentz.cpp"
#undef main

void pushKey(int k)
{
    { std::lock_guard<std::mutex> g(mtx); keys.push_back(k); }
    keyReady.notify_one();
}

const char* MENU[] = { "Add New Car", "View All Cars", "Search Car", "Filter / Recommend",
    "Rent a Car", "Return a Car", "Update Car", "Delete Car", "View Rental Records",
    "Search Booking", "Sort Cars by Rent", "Exit" };

LRESULT CALLBACK proc(HWND h, UINT msg, WPARAM wp, LPARAM lp)
{
    if (msg == WM_APP)
    {
        std::string copy;
        { std::lock_guard<std::mutex> g(mtx); copy = screenText; }
        SetWindowTextA(outBox, copy.c_str());
        SendMessageA(outBox, EM_SETSEL, copy.size(), copy.size());
        SendMessageA(outBox, EM_SCROLLCARET, 0, 0);
        return 0;
    }
    if (msg == WM_COMMAND && HIWORD(wp) == BN_CLICKED && LOWORD(wp) >= 100)
    {
        int choice = LOWORD(wp) - 100;
        bool atMenu;
        { std::lock_guard<std::mutex> g(mtx); atMenu = screenText.find("UP/DOWN: Navigate") != std::string::npos; }

        if (choice == 12) pushKey(27);             // Cancel / Back
        else if (atMenu)
        {
            for (int i = 0; i < choice; i++) { pushKey(224); pushKey(80); }
            pushKey(13);
        }
        else MessageBoxA(h, "Finish this step first, or click Cancel / Back.", "Car Rental", MB_OK);

        SetFocus(outBox);
        return 0;
    }
    if (msg == WM_DESTROY) { PostQuitMessage(0); return 0; }
    return DefWindowProcA(h, msg, wp, lp);
}

int WINAPI WinMain(HINSTANCE inst, HINSTANCE, LPSTR, int show)
{
    WNDCLASSA wc{};
    wc.lpfnWndProc = proc;
    wc.hInstance = inst;
    wc.hbrBackground = CreateSolidBrush(RGB(22, 45, 80));
    wc.lpszClassName = "CarRentalWindow";
    RegisterClassA(&wc);

    DWORD style = WS_OVERLAPPED | WS_CAPTION | WS_SYSMENU | WS_MINIMIZEBOX;
    RECT r = { 0, 0, 1080, 620 };
    AdjustWindowRect(&r, style, FALSE);
    mainWin = CreateWindowExA(0, wc.lpszClassName, "Car Rental Management System", style,
        CW_USEDEFAULT, CW_USEDEFAULT, r.right - r.left, r.bottom - r.top, NULL, NULL, inst, NULL);

    HFONT ui = CreateFontA(-16, 0, 0, 0, FW_SEMIBOLD, 0, 0, 0, DEFAULT_CHARSET, 0, 0, CLEARTYPE_QUALITY, 0, "Segoe UI");
    HFONT mono = CreateFontA(-16, 0, 0, 0, FW_NORMAL, 0, 0, 0, DEFAULT_CHARSET, 0, 0, CLEARTYPE_QUALITY, FIXED_PITCH, "Consolas");

    for (int i = 0; i <= 12; i++)
    {
        HWND b = CreateWindowExA(0, "BUTTON", i < 12 ? MENU[i] : "Cancel / Back", WS_CHILD | WS_VISIBLE,
            12, 12 + i * 46, 200, 40, mainWin, (HMENU)(INT_PTR)(100 + i), inst, NULL);
        SendMessageA(b, WM_SETFONT, (WPARAM)ui, TRUE);
    }

    outBox = CreateWindowExA(WS_EX_CLIENTEDGE, "EDIT", "", WS_CHILD | WS_VISIBLE | WS_VSCROLL | WS_HSCROLL |
        ES_MULTILINE | ES_READONLY | ES_AUTOVSCROLL | ES_AUTOHSCROLL,
        226, 12, 842, 596, mainWin, NULL, inst, NULL);
    SendMessageA(outBox, WM_SETFONT, (WPARAM)mono, TRUE);
    SendMessageA(outBox, EM_SETLIMITTEXT, 0, 0);

    ShowWindow(mainWin, show);
    SetFocus(outBox);

    static ScreenBuffer buffer;
    std::cout.rdbuf(&buffer);
    std::thread([] { consoleMain(); PostMessageA(mainWin, WM_CLOSE, 0, 0); }).detach();

    MSG m;
    while (GetMessageA(&m, NULL, 0, 0) > 0)
    {
        if (m.message == WM_KEYDOWN && (m.wParam == VK_UP || m.wParam == VK_DOWN))
        {
            pushKey(224);
            pushKey(m.wParam == VK_UP ? 72 : 80);
            continue;
        }
        TranslateMessage(&m);
        if (m.message == WM_CHAR) pushKey((int)m.wParam);   // typing goes to your code
        else DispatchMessageA(&m);
    }
    ExitProcess(0);
}
