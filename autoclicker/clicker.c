/* 鼠标连点器 - Win32 Unicode, 无第三方依赖, mingw 交叉编译
 * 功能: 抓取鼠标位置(3 秒倒计时后捕获) / 按毫秒间隔自动点击指定位置 / 单击-双击选择 / 启动-停止切换 / F10 强制停止
 */
#include <windows.h>
#include <stdlib.h>

#define IDC_X            101
#define IDC_Y            102
#define IDC_INTERVAL     103
#define IDC_BTN_CAP      104
#define IDC_BTN_START    105
#define IDC_STATUS       106
#define IDC_RADIO_SINGLE 107
#define IDC_RADIO_DOUBLE 108

#define IDT_CAPTURE  1
#define IDT_CLICK    2
#define HOTKEY_STOP  1

static HWND hX, hY, hInterval, hBtnCap, hBtnStart, hStatus;
static HWND hRadioSingle, hRadioDouble;
static BOOL running = FALSE;
static int captureLeft = 0;
static int targetX = 0, targetY = 0;
static UINT intervalMs = 1000;
static long clickCount = 0;

static void SetStatus(const wchar_t *s) {
    SetWindowTextW(hStatus, s);
}

static int GetEditInt(HWND h) {
    wchar_t buf[64];
    GetWindowTextW(h, buf, 64);
    return _wtoi(buf);
}

static void SetEditInt(HWND h, int v) {
    wchar_t buf[64];
    wsprintfW(buf, L"%d", v);
    SetWindowTextW(h, buf);
}

static void DoOneClick(void) {
    INPUT in[2];
    ZeroMemory(in, sizeof(in));
    in[0].type = INPUT_MOUSE;
    in[0].mi.dwFlags = MOUSEEVENTF_LEFTDOWN;
    in[1].type = INPUT_MOUSE;
    in[1].mi.dwFlags = MOUSEEVENTF_LEFTUP;
    SendInput(2, in, sizeof(INPUT));
}

static BOOL IsDoubleMode(void) {
    return SendMessageW(hRadioDouble, BM_GETCHECK, 0, 0) == BST_CHECKED;
}

static LRESULT CALLBACK WndProc(HWND hwnd, UINT msg, WPARAM wp, LPARAM lp) {
    switch (msg) {
    case WM_CREATE: {
        HFONT font = (HFONT)GetStockObject(DEFAULT_GUI_FONT);
        HWND c;
        c = CreateWindowW(L"STATIC", L"点击位置 X:", WS_VISIBLE | WS_CHILD,
                          16, 18, 84, 20, hwnd, NULL, NULL, NULL);
        SendMessageW(c, WM_SETFONT, (WPARAM)font, TRUE);
        hX = CreateWindowW(L"EDIT", L"500", WS_VISIBLE | WS_CHILD | WS_BORDER | ES_NUMBER,
                           100, 16, 70, 22, hwnd, (HMENU)IDC_X, NULL, NULL);
        SendMessageW(hX, WM_SETFONT, (WPARAM)font, TRUE);
        c = CreateWindowW(L"STATIC", L"Y:", WS_VISIBLE | WS_CHILD,
                          182, 18, 20, 20, hwnd, NULL, NULL, NULL);
        SendMessageW(c, WM_SETFONT, (WPARAM)font, TRUE);
        hY = CreateWindowW(L"EDIT", L"300", WS_VISIBLE | WS_CHILD | WS_BORDER | ES_NUMBER,
                           204, 16, 70, 22, hwnd, (HMENU)IDC_Y, NULL, NULL);
        SendMessageW(hY, WM_SETFONT, (WPARAM)font, TRUE);
        hBtnCap = CreateWindowW(L"BUTTON", L"抓取位置(3秒后捕获)",
                                WS_VISIBLE | WS_CHILD | BS_PUSHBUTTON,
                                16, 52, 258, 28, hwnd, (HMENU)IDC_BTN_CAP, NULL, NULL);
        SendMessageW(hBtnCap, WM_SETFONT, (WPARAM)font, TRUE);
        c = CreateWindowW(L"STATIC", L"点击间隔(毫秒):", WS_VISIBLE | WS_CHILD,
                          16, 96, 104, 20, hwnd, NULL, NULL, NULL);
        SendMessageW(c, WM_SETFONT, (WPARAM)font, TRUE);
        hInterval = CreateWindowW(L"EDIT", L"1000", WS_VISIBLE | WS_CHILD | WS_BORDER | ES_NUMBER,
                                 124, 94, 80, 22, hwnd, (HMENU)IDC_INTERVAL, NULL, NULL);
        SendMessageW(hInterval, WM_SETFONT, (WPARAM)font, TRUE);
        c = CreateWindowW(L"STATIC", L"点击方式:", WS_VISIBLE | WS_CHILD,
                          16, 130, 70, 20, hwnd, NULL, NULL, NULL);
        SendMessageW(c, WM_SETFONT, (WPARAM)font, TRUE);
        hRadioSingle = CreateWindowW(L"BUTTON", L"单击",
                                     WS_VISIBLE | WS_CHILD | BS_AUTORADIOBUTTON | WS_GROUP,
                                     90, 128, 60, 20, hwnd, (HMENU)IDC_RADIO_SINGLE, NULL, NULL);
        SendMessageW(hRadioSingle, WM_SETFONT, (WPARAM)font, TRUE);
        SendMessageW(hRadioSingle, BM_SETCHECK, BST_CHECKED, 0);
        hRadioDouble = CreateWindowW(L"BUTTON", L"双击",
                                     WS_VISIBLE | WS_CHILD | BS_AUTORADIOBUTTON,
                                     160, 128, 60, 20, hwnd, (HMENU)IDC_RADIO_DOUBLE, NULL, NULL);
        SendMessageW(hRadioDouble, WM_SETFONT, (WPARAM)font, TRUE);
        hBtnStart = CreateWindowW(L"BUTTON", L"启动",
                                  WS_VISIBLE | WS_CHILD | BS_PUSHBUTTON,
                                  16, 160, 258, 30, hwnd, (HMENU)IDC_BTN_START, NULL, NULL);
        SendMessageW(hBtnStart, WM_SETFONT, (WPARAM)font, TRUE);
        hStatus = CreateWindowW(L"STATIC", L"就绪。先点“抓取位置”,3秒内把鼠标移到目标处停住。",
                                WS_VISIBLE | WS_CHILD,
                                16, 204, 258, 40, hwnd, (HMENU)IDC_STATUS, NULL, NULL);
        SendMessageW(hStatus, WM_SETFONT, (WPARAM)font, TRUE);
        c = CreateWindowW(L"STATIC", L"提示:运行中按 F10 可强制停止。",
                          WS_VISIBLE | WS_CHILD,
                          16, 248, 258, 20, hwnd, NULL, NULL, NULL);
        SendMessageW(c, WM_SETFONT, (WPARAM)font, TRUE);
        RegisterHotKey(hwnd, HOTKEY_STOP, 0, VK_F10);
        return 0;
    }
    case WM_COMMAND: {
        int id = LOWORD(wp);
        if (id == IDC_BTN_CAP && !running && captureLeft == 0) {
            captureLeft = 3;
            EnableWindow(hBtnCap, FALSE);
            EnableWindow(hBtnStart, FALSE);
            SetStatus(L"倒计时 3 秒,请把鼠标移到目标位置停住...");
            SetTimer(hwnd, IDT_CAPTURE, 1000, NULL);
        } else if (id == IDC_BTN_START) {
            if (!running) {
                int iv = GetEditInt(hInterval);
                if (iv < 10) iv = 10;
                SetEditInt(hInterval, iv);
                intervalMs = (UINT)iv;
                targetX = GetEditInt(hX);
                targetY = GetEditInt(hY);
                clickCount = 0;
                running = TRUE;
                SetWindowTextW(hBtnStart, L"停止");
                EnableWindow(hBtnCap, FALSE);
                EnableWindow(hX, FALSE);
                EnableWindow(hY, FALSE);
                EnableWindow(hInterval, FALSE);
                EnableWindow(hRadioSingle, FALSE);
                EnableWindow(hRadioDouble, FALSE);
                SetStatus(L"运行中...");
                SetTimer(hwnd, IDT_CLICK, intervalMs, NULL);
            } else {
                BOOL dbl = IsDoubleMode();
                KillTimer(hwnd, IDT_CLICK);
                running = FALSE;
                SetWindowTextW(hBtnStart, L"启动");
                EnableWindow(hBtnCap, TRUE);
                EnableWindow(hX, TRUE);
                EnableWindow(hY, TRUE);
                EnableWindow(hInterval, TRUE);
                EnableWindow(hRadioSingle, TRUE);
                EnableWindow(hRadioDouble, TRUE);
                wchar_t buf[128];
                wsprintfW(buf, dbl ? L"已停止,共双击 %ld 次。" : L"已停止,共点击 %ld 次。", clickCount);
                SetStatus(buf);
            }
        }
        return 0;
    }
    case WM_TIMER: {
        if (wp == IDT_CAPTURE) {
            captureLeft--;
            if (captureLeft > 0) {
                wchar_t buf[128];
                wsprintfW(buf, L"倒计时 %d 秒,请把鼠标移到目标位置停住...", captureLeft);
                SetStatus(buf);
            } else {
                KillTimer(hwnd, IDT_CAPTURE);
                POINT pt;
                GetCursorPos(&pt);
                SetEditInt(hX, pt.x);
                SetEditInt(hY, pt.y);
                EnableWindow(hBtnCap, TRUE);
                EnableWindow(hBtnStart, TRUE);
                wchar_t buf[128];
                wsprintfW(buf, L"已捕获位置 X=%ld Y=%ld,填好间隔后点“启动”。", pt.x, pt.y);
                SetStatus(buf);
            }
        } else if (wp == IDT_CLICK && running) {
            BOOL dbl = IsDoubleMode();
            SetCursorPos(targetX, targetY);
            DoOneClick();
            if (dbl) {
                Sleep(60);
                DoOneClick();
            }
            clickCount++;
            wchar_t buf[128];
            wsprintfW(buf, dbl ? L"运行中,已双击 %ld 次(按 F10 停止)。" : L"运行中,已点击 %ld 次(按 F10 停止)。", clickCount);
            SetStatus(buf);
        }
        return 0;
    }
    case WM_HOTKEY: {
        if (wp == HOTKEY_STOP && running) {
            BOOL dbl = IsDoubleMode();
            KillTimer(hwnd, IDT_CLICK);
            running = FALSE;
            SetWindowTextW(hBtnStart, L"启动");
            EnableWindow(hBtnCap, TRUE);
            EnableWindow(hX, TRUE);
            EnableWindow(hY, TRUE);
            EnableWindow(hInterval, TRUE);
            EnableWindow(hRadioSingle, TRUE);
            EnableWindow(hRadioDouble, TRUE);
            wchar_t buf[128];
            wsprintfW(buf, dbl ? L"已停止(F10),共双击 %ld 次。" : L"已停止(F10),共点击 %ld 次。", clickCount);
            SetStatus(buf);
        }
        return 0;
    }
    case WM_DESTROY: {
        UnregisterHotKey(hwnd, HOTKEY_STOP);
        PostQuitMessage(0);
        return 0;
    }
    }
    return DefWindowProcW(hwnd, msg, wp, lp);
}

int WINAPI WinMain(HINSTANCE hInst, HINSTANCE hPrev, LPSTR cmd, int show) {
    WNDCLASSW wc;
    ZeroMemory(&wc, sizeof(wc));
    wc.lpfnWndProc = WndProc;
    wc.hInstance = hInst;
    wc.hCursor = LoadCursorW(NULL, (LPCWSTR)IDC_ARROW);
    wc.hbrBackground = (HBRUSH)(COLOR_BTNFACE + 1);
    wc.lpszClassName = L"AutoClicker";
    RegisterClassW(&wc);

    HWND hwnd = CreateWindowExW(WS_EX_TOPMOST, L"AutoClicker", L"鼠标连点器",
                                WS_OVERLAPPED | WS_CAPTION | WS_SYSMENU | WS_MINIMIZEBOX,
                                CW_USEDEFAULT, CW_USEDEFAULT, 306, 310,
                                NULL, NULL, hInst, NULL);
    ShowWindow(hwnd, show);
    UpdateWindow(hwnd);

    MSG m;
    while (GetMessageW(&m, NULL, 0, 0)) {
        TranslateMessage(&m);
        DispatchMessageW(&m);
    }
    return (int)m.wParam;
}
