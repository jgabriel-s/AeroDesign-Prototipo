#include "framework.h"
#include "AeroDesign Prototipo.h"
#include "SpreadsheetGrid.h"
#include "WingDesignPanel.h"

#include <commctrl.h>
#include <commdlg.h>
#include <windowsx.h>

#include <algorithm>
#include <memory>
#include <sstream>
#include <string>
#include <vector>

#pragma comment(lib, "Comdlg32.lib")
#pragma comment(linker,"\"/manifestdependency:type='win32' name='Microsoft.Windows.Common-Controls' version='6.0.0.0' processorArchitecture='*' publicKeyToken='6595b64144ccf1df' language='*'\"")

#define MAX_LOADSTRING 100

namespace {

constexpr int kActionBarHeight = 38;
constexpr int kSheetTabHeight = 30;
constexpr int kStatusBarHeight = 24;

constexpr COLORREF kActionBarBg = RGB(243, 243, 243);
constexpr COLORREF kBorderColor = RGB(212, 212, 212);
constexpr COLORREF kSheetTabBarBg = RGB(230, 230, 230);
constexpr COLORREF kExcelGreen = RGB(33, 115, 70);
constexpr COLORREF kAmberColor = RGB(180, 95, 6);
constexpr COLORREF kWarnRed = RGB(180, 50, 35);

HINSTANCE hInst;
WCHAR szTitle[MAX_LOADSTRING];
WCHAR szWindowClass[MAX_LOADSTRING];

std::unique_ptr<SpreadsheetGrid> g_grid;
std::unique_ptr<WingDesignPanel> g_wingPanel;
HWND g_btnCalc = nullptr;
HWND g_btnUpdateAll = nullptr;
HWND g_btnUpdateOne = nullptr;
HFONT g_uiFont = nullptr;
HFONT g_uiBoldFont = nullptr;
HBRUSH g_actionBarBrush = nullptr;
std::vector<RECT> g_tabRects;

int ComputeLeftPaneWidth(int totalWidth) {
    if (totalWidth <= 760) {
        return std::max(300, totalWidth / 2);
    }
    return std::clamp((totalWidth * 44) / 100, 445, 540);
}

std::wstring FormatStatusNumber(double value) {
    std::wostringstream oss;
    oss.precision(8);
    oss << value;
    return oss.str();
}

void SyncUIFromGrid() {
    if (!g_grid) return;

    const SpreadsheetModel& model = g_grid->Model();
    if (g_wingPanel) {
        g_wingPanel->SetWingData(model.ComputeWingGeometry());
    }

    int totalMismatches = model.TotalMismatchCount();
    if (g_btnUpdateAll) {
        std::wstring text = totalMismatches > 0
            ? (L"Atualizar Todos (" + std::to_wstring(totalMismatches) + L")")
            : L"Atualizar Todos";
        SetWindowTextW(g_btnUpdateAll, text.c_str());
        EnableWindow(g_btnUpdateAll, totalMismatches > 0 ? TRUE : FALSE);
    }

    if (g_btnUpdateOne) {
        EnableWindow(g_btnUpdateOne, g_grid->HasSelectedMismatch() ? TRUE : FALSE);
    }

    HWND mainHwnd = GetParent(g_grid->GetHwnd());
    if (mainHwnd) {
        RECT client;
        GetClientRect(mainHwnd, &client);
        RECT bottomRect{
            0,
            std::max(0L, client.bottom - kStatusBarHeight - kSheetTabHeight),
            client.right,
            client.bottom
        };
        InvalidateRect(mainHwnd, &bottomRect, FALSE);
    }
}

void HandleOpenCSV(HWND hWnd) {
    WCHAR fileName[MAX_PATH] = L"";
    OPENFILENAMEW ofn = {};
    ofn.lStructSize = sizeof(ofn);
    ofn.hwndOwner = hWnd;
    ofn.lpstrFilter = L"Arquivos CSV (*.csv)\0*.csv\0Todos os Arquivos (*.*)\0*.*\0";
    ofn.lpstrFile = fileName;
    ofn.nMaxFile = MAX_PATH;
    ofn.Flags = OFN_FILEMUSTEXIST | OFN_PATHMUSTEXIST;
    ofn.lpstrDefExt = L"csv";

    if (GetOpenFileNameW(&ofn)) {
        if (!g_grid->LoadCSV(fileName)) {
            MessageBoxW(hWnd, L"Não foi possível abrir o arquivo CSV selecionado.", L"Erro", MB_ICONERROR);
        }
    }
}

void HandleSaveCSV(HWND hWnd) {
    WCHAR fileName[MAX_PATH] = L"aerodesign_parametros.csv";
    OPENFILENAMEW ofn = {};
    ofn.lStructSize = sizeof(ofn);
    ofn.hwndOwner = hWnd;
    ofn.lpstrFilter = L"Arquivos CSV (*.csv)\0*.csv\0Todos os Arquivos (*.*)\0*.*\0";
    ofn.lpstrFile = fileName;
    ofn.nMaxFile = MAX_PATH;
    ofn.Flags = OFN_OVERWRITEPROMPT | OFN_PATHMUSTEXIST;
    ofn.lpstrDefExt = L"csv";

    if (GetSaveFileNameW(&ofn)) {
        if (!g_grid->SaveCSV(fileName)) {
            MessageBoxW(hWnd, L"Não foi possível salvar o arquivo CSV.", L"Erro", MB_ICONERROR);
        }
    }
}

void PaintSheetTabs(HDC hdc, const RECT& clientRc, int leftPaneWidth) {
    int tabTop = clientRc.bottom - kStatusBarHeight - kSheetTabHeight;
    int tabBottom = clientRc.bottom - kStatusBarHeight;
    if (tabTop < kActionBarHeight || !g_grid) return;

    RECT barRect{ 0, tabTop, leftPaneWidth, tabBottom };
    HBRUSH tabBarBrush = CreateSolidBrush(kSheetTabBarBg);
    HBRUSH activeTabBrush = CreateSolidBrush(RGB(255, 255, 255));
    HBRUSH greenBrush = CreateSolidBrush(kExcelGreen);
    HBRUSH amberBrush = CreateSolidBrush(kAmberColor);
    HPEN borderPen = CreatePen(PS_SOLID, 1, kBorderColor);

    FillRect(hdc, &barRect, tabBarBrush);

    HPEN oldPen = static_cast<HPEN>(SelectObject(hdc, borderPen));
    MoveToEx(hdc, 0, tabTop, nullptr);
    LineTo(hdc, leftPaneWidth, tabTop);

    const SpreadsheetModel& model = g_grid->Model();
    int areaCount = model.AreaCount();
    int activeIdx = model.ActiveAreaIndex();
    g_tabRects.resize(areaCount);

    SetBkMode(hdc, TRANSPARENT);
    HGDIOBJ oldFont = SelectObject(hdc, g_uiFont);

    int x = 6;
    for (int i = 0; i < areaCount; ++i) {
        int mismatches = model.MismatchCountInArea(i);
        std::wstring label = model.GetArea(i).name;
        if (mismatches > 0) {
            label += L" (" + std::to_wstring(mismatches) + L")";
        }
        bool isActive = (i == activeIdx);

        SelectObject(hdc, isActive ? g_uiBoldFont : g_uiFont);
        SIZE textSz = {};
        GetTextExtentPoint32W(hdc, label.c_str(), static_cast<int>(label.size()), &textSz);
        int tabWidth = std::max(54, static_cast<int>(textSz.cx) + 18);

        RECT tabRc{ x, tabTop + (isActive ? 0 : 2), std::min(leftPaneWidth - 2, x + tabWidth), tabBottom };
        g_tabRects[i] = tabRc;
        if (tabRc.right <= tabRc.left) continue;

        if (isActive) {
            FillRect(hdc, &tabRc, activeTabBrush);
            RECT accent{ tabRc.left, tabRc.bottom - 3, tabRc.right, tabRc.bottom };
            FillRect(hdc, &accent, mismatches > 0 ? amberBrush : greenBrush);
        }

        SelectObject(hdc, borderPen);
        MoveToEx(hdc, tabRc.right - 1, tabRc.top + 2, nullptr);
        LineTo(hdc, tabRc.right - 1, tabRc.bottom - 2);
        if (isActive) {
            MoveToEx(hdc, tabRc.left, tabRc.top, nullptr);
            LineTo(hdc, tabRc.left, tabRc.bottom);
        }

        COLORREF textCol = RGB(68, 68, 68);
        if (mismatches > 0) {
            textCol = kAmberColor;
        }
        else if (isActive) {
            textCol = kExcelGreen;
        }
        SetTextColor(hdc, textCol);
        DrawTextW(hdc, label.c_str(), static_cast<int>(label.size()), &tabRc,
            DT_CENTER | DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS | DT_NOPREFIX);

        x += tabWidth + 2;
    }

    SelectObject(hdc, oldFont);
    SelectObject(hdc, oldPen);
    DeleteObject(tabBarBrush);
    DeleteObject(activeTabBrush);
    DeleteObject(greenBrush);
    DeleteObject(amberBrush);
    DeleteObject(borderPen);
}

void PaintMainChrome(HWND hWnd, HDC hdc) {
    RECT rc;
    GetClientRect(hWnd, &rc);
    int leftWidth = ComputeLeftPaneWidth(rc.right - rc.left);

    // Top Action Bar background on left pane
    RECT actionRect{ 0, 0, leftWidth, kActionBarHeight };
    FillRect(hdc, &actionRect, g_actionBarBrush);

    HPEN borderPen = CreatePen(PS_SOLID, 1, kBorderColor);
    HPEN oldPen = static_cast<HPEN>(SelectObject(hdc, borderPen));
    MoveToEx(hdc, 0, kActionBarHeight - 1, nullptr);
    LineTo(hdc, leftWidth, kActionBarHeight - 1);
    SelectObject(hdc, oldPen);
    DeleteObject(borderPen);

    if (rc.bottom > kActionBarHeight + kSheetTabHeight + kStatusBarHeight) {
        PaintSheetTabs(hdc, rc, leftWidth);
    }

    if (rc.bottom > kStatusBarHeight) {
        RECT statusRect{ 0, rc.bottom - kStatusBarHeight, rc.right, rc.bottom };
        bool hasError = (g_grid && !g_grid->StatusMessage().empty() &&
            g_grid->StatusMessage().find(L"inválido") != std::wstring::npos);
        bool hasDivergence = (g_grid && !hasError &&
            (g_grid->StatusMessage().find(L"Divergência") != std::wstring::npos ||
                g_grid->StatusMessage().find(L"divergência") != std::wstring::npos));

        COLORREF bgCol = kExcelGreen;
        if (hasError) bgCol = kWarnRed;
        else if (hasDivergence) bgCol = kAmberColor;

        HBRUSH statusBrush = CreateSolidBrush(bgCol);
        FillRect(hdc, &statusRect, statusBrush);
        DeleteObject(statusBrush);

        HGDIOBJ oldFont = SelectObject(hdc, g_uiFont);
        SetBkMode(hdc, TRANSPARENT);
        SetTextColor(hdc, RGB(255, 255, 255));

        std::wstring leftText;
        if (g_grid && !g_grid->StatusMessage().empty()) {
            leftText = g_grid->StatusMessage();
        }
        else if (g_grid && g_grid->IsEditing()) {
            leftText = L"Editar (insira um número double)";
        }
        else {
            leftText = L"Pronto  |  Clique em 'Calcular' (F5) para preencher e checar consistência";
        }

        RECT leftStatus{ 12, statusRect.top, (rc.right * 2) / 3, statusRect.bottom };
        DrawTextW(hdc, leftText.c_str(), static_cast<int>(leftText.size()), &leftStatus,
            DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS | DT_NOPREFIX);

        if (g_grid) {
            const SpreadsheetModel& model = g_grid->Model();
            CellRange sel = g_grid->SelectionRange();
            bool multiCell = (sel.startRow != sel.endRow) || (sel.startCol != sel.endCol);
            std::wstring statsText = model.ActiveArea().name + L": " +
                std::to_wstring(model.FilledCountInActiveArea()) + L"/" +
                std::to_wstring(model.RowCount()) + L" medidas";

            if (multiCell) {
                RangeStats st = model.ComputeStats(sel);
                if (st.numericCount > 0) {
                    statsText += L"   |   Média: " + FormatStatusNumber(st.average) +
                        L"   Soma: " + FormatStatusNumber(st.sum);
                }
            }

            RECT rightStatus{ rc.right / 2, statusRect.top, rc.right - 14, statusRect.bottom };
            DrawTextW(hdc, statsText.c_str(), static_cast<int>(statsText.size()), &rightStatus,
                DT_RIGHT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);
        }

        SelectObject(hdc, oldFont);
    }
}

void HandleTabBarClick(int x, int y) {
    if (!g_grid) return;
    for (size_t i = 0; i < g_tabRects.size(); ++i) {
        POINT pt{ x, y };
        if (PtInRect(&g_tabRects[i], pt)) {
            g_grid->SwitchArea(static_cast<int>(i));
            SetFocus(g_grid->GetHwnd());
            return;
        }
    }
}

void LayoutActionButtons(int leftWidth) {
    int pad = 8;
    int gap = 6;
    int avail = std::max(260, leftWidth - 2 * pad - 2 * gap);
    int wCalc = (avail * 24) / 100;
    int wAll = (avail * 38) / 100;
    int wOne = avail - wCalc - wAll;

    if (g_btnCalc) {
        MoveWindow(g_btnCalc, pad, 6, wCalc, 26, TRUE);
    }
    if (g_btnUpdateAll) {
        MoveWindow(g_btnUpdateAll, pad + wCalc + gap, 6, wAll, 26, TRUE);
    }
    if (g_btnUpdateOne) {
        MoveWindow(g_btnUpdateOne, pad + wCalc + gap + wAll + gap, 6, wOne, 26, TRUE);
    }
}

} // namespace

// Forward declarations of functions included in this code module:
ATOM                MyRegisterClass(HINSTANCE hInstance);
BOOL                InitInstance(HINSTANCE, int);
LRESULT CALLBACK    WndProc(HWND, UINT, WPARAM, LPARAM);
INT_PTR CALLBACK    About(HWND, UINT, WPARAM, LPARAM);

int APIENTRY wWinMain(_In_ HINSTANCE hInstance,
_In_opt_ HINSTANCE hPrevInstance,
_In_ LPWSTR    lpCmdLine,
_In_ int       nCmdShow)
{
UNREFERENCED_PARAMETER(hPrevInstance);
UNREFERENCED_PARAMETER(lpCmdLine);

INITCOMMONCONTROLSEX icc = { sizeof(icc), ICC_STANDARD_CLASSES };
InitCommonControlsEx(&icc);

LoadStringW(hInstance, IDS_APP_TITLE, szTitle, MAX_LOADSTRING);
LoadStringW(hInstance, IDC_AERODESIGNPROTOTIPO, szWindowClass, MAX_LOADSTRING);
MyRegisterClass(hInstance);

if (!InitInstance(hInstance, nCmdShow))
{
    return FALSE;
}

HACCEL hAccelTable = LoadAccelerators(hInstance, MAKEINTRESOURCE(IDC_AERODESIGNPROTOTIPO));
MSG msg;

while (GetMessage(&msg, nullptr, 0, 0))
{
    if (!TranslateAccelerator(msg.hwnd, hAccelTable, &msg))
    {
        TranslateMessage(&msg);
        DispatchMessage(&msg);
    }
}

return (int)msg.wParam;
}

ATOM MyRegisterClass(HINSTANCE hInstance)
{
WNDCLASSEXW wcex;

wcex.cbSize = sizeof(WNDCLASSEX);

wcex.style = CS_HREDRAW | CS_VREDRAW;
wcex.lpfnWndProc = WndProc;
wcex.cbClsExtra = 0;
wcex.cbWndExtra = 0;
wcex.hInstance = hInstance;
wcex.hIcon = LoadIcon(hInstance, MAKEINTRESOURCE(IDI_AERODESIGNPROTOTIPO));
wcex.hCursor = LoadCursor(nullptr, IDC_ARROW);
wcex.hbrBackground = (HBRUSH)(COLOR_WINDOW + 1);
wcex.lpszMenuName = MAKEINTRESOURCEW(IDC_AERODESIGNPROTOTIPO);
wcex.lpszClassName = szWindowClass;
wcex.hIconSm = LoadIcon(wcex.hInstance, MAKEINTRESOURCE(IDI_SMALL));

return RegisterClassExW(&wcex);
}

BOOL InitInstance(HINSTANCE hInstance, int nCmdShow)
{
hInst = hInstance;

HWND hWnd = CreateWindowW(szWindowClass, szTitle, WS_OVERLAPPEDWINDOW | WS_CLIPCHILDREN,
    CW_USEDEFAULT, 0, 1240, 750, nullptr, nullptr, hInstance, nullptr);

if (!hWnd)
{
    return FALSE;
}

ShowWindow(hWnd, nCmdShow);
UpdateWindow(hWnd);

return TRUE;
}

LRESULT CALLBACK WndProc(HWND hWnd, UINT message, WPARAM wParam, LPARAM lParam)
{
switch (message)
{
case WM_CREATE:
{
    g_uiFont = CreateFontW(
        -13, 0, 0, 0, FW_NORMAL, FALSE, FALSE, FALSE,
        DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS, CLEARTYPE_QUALITY,
        DEFAULT_PITCH | FF_DONTCARE, L"Segoe UI");
    g_uiBoldFont = CreateFontW(
        -13, 0, 0, 0, FW_SEMIBOLD, FALSE, FALSE, FALSE,
        DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS, CLEARTYPE_QUALITY,
        DEFAULT_PITCH | FF_DONTCARE, L"Segoe UI");
    g_actionBarBrush = CreateSolidBrush(kActionBarBg);

    g_btnCalc = CreateWindowExW(
        0, L"BUTTON", L"Calcular",
        WS_CHILD | WS_VISIBLE | BS_DEFPUSHBUTTON,
        8, 6, 95, 26,
        hWnd, reinterpret_cast<HMENU>(static_cast<INT_PTR>(IDM_CALC_RUN)), hInst, nullptr);
    SendMessageW(g_btnCalc, WM_SETFONT, reinterpret_cast<WPARAM>(g_uiBoldFont), TRUE);

    g_btnUpdateAll = CreateWindowExW(
        0, L"BUTTON", L"Atualizar Todos",
        WS_CHILD | WS_VISIBLE | BS_PUSHBUTTON,
        109, 6, 145, 26,
        hWnd, reinterpret_cast<HMENU>(static_cast<INT_PTR>(IDM_CALC_UPDATE_ALL)), hInst, nullptr);
    SendMessageW(g_btnUpdateAll, WM_SETFONT, reinterpret_cast<WPARAM>(g_uiFont), TRUE);

    g_btnUpdateOne = CreateWindowExW(
        0, L"BUTTON", L"Atualizar Individual",
        WS_CHILD | WS_VISIBLE | BS_PUSHBUTTON,
        260, 6, 155, 26,
        hWnd, reinterpret_cast<HMENU>(static_cast<INT_PTR>(IDM_CALC_UPDATE_ONE)), hInst, nullptr);
    SendMessageW(g_btnUpdateOne, WM_SETFONT, reinterpret_cast<WPARAM>(g_uiFont), TRUE);

    g_grid = std::make_unique<SpreadsheetGrid>();
    g_grid->Create(hWnd, hInst, 0, kActionBarHeight, 480, 500);

    g_wingPanel = std::make_unique<WingDesignPanel>();
    g_wingPanel->Create(hWnd, hInst, 480, 0, 700, 540);

    g_grid->SetOnStateChanged([]() { SyncUIFromGrid(); });
    SyncUIFromGrid();
    SetFocus(g_grid->GetHwnd());
}
break;

case WM_SIZE:
{
    int width = LOWORD(lParam);
    int height = HIWORD(lParam);
    int leftWidth = ComputeLeftPaneWidth(width);
    int rightWidth = std::max(100, width - leftWidth);
    int contentHeight = std::max(50, height - kStatusBarHeight);
    int gridHeight = std::max(50, contentHeight - kActionBarHeight - kSheetTabHeight);

    LayoutActionButtons(leftWidth);

    if (g_grid && g_grid->GetHwnd()) {
        MoveWindow(g_grid->GetHwnd(), 0, kActionBarHeight, leftWidth, gridHeight, TRUE);
    }
    if (g_wingPanel && g_wingPanel->GetHwnd()) {
        MoveWindow(g_wingPanel->GetHwnd(), leftWidth, 0, rightWidth, contentHeight, TRUE);
    }
}
break;

case WM_LBUTTONDOWN:
    HandleTabBarClick(GET_X_LPARAM(lParam), GET_Y_LPARAM(lParam));
    break;

case WM_SETFOCUS:
    if (g_grid && g_grid->GetHwnd()) {
        SetFocus(g_grid->GetHwnd());
    }
    break;

case WM_COMMAND:
{
    int wmId = LOWORD(wParam);
    switch (wmId)
    {
    case IDM_CALC_RUN:
        if (g_grid) {
            g_grid->RunCalculations();
            SetFocus(g_grid->GetHwnd());
        }
        break;
    case IDM_CALC_UPDATE_ALL:
        if (g_grid) {
            g_grid->UpdateAllMismatches();
            SetFocus(g_grid->GetHwnd());
        }
        break;
    case IDM_CALC_UPDATE_ONE:
        if (g_grid) {
            g_grid->UpdateSelectedMismatch();
            SetFocus(g_grid->GetHwnd());
        }
        break;
    case IDM_FILE_CLEAR_AREA:
        if (g_grid) g_grid->ClearActiveArea();
        break;
    case IDM_FILE_NEW:
        if (g_grid) g_grid->ClearAll();
        break;
    case IDM_FILE_OPEN:
        if (g_grid) HandleOpenCSV(hWnd);
        break;
    case IDM_FILE_SAVE:
        if (g_grid) HandleSaveCSV(hWnd);
        break;
    case IDM_FILE_SAMPLE:
        if (g_grid) g_grid->PopulateSampleData();
        break;
    case IDM_EDIT_UNDO:
        if (g_grid) g_grid->Undo();
        break;
    case IDM_EDIT_REDO:
        if (g_grid) g_grid->Redo();
        break;
    case IDM_EDIT_CUT:
        if (g_grid) g_grid->CutSelection();
        break;
    case IDM_EDIT_COPY:
        if (g_grid) g_grid->CopySelection();
        break;
    case IDM_EDIT_PASTE:
        if (g_grid) g_grid->PasteClipboard();
        break;
    case IDM_EDIT_CLEAR:
        if (g_grid) g_grid->ClearSelection();
        break;
    case IDM_ABOUT:
        DialogBox(hInst, MAKEINTRESOURCE(IDD_ABOUTBOX), hWnd, About);
        break;
    case IDM_EXIT:
        DestroyWindow(hWnd);
        break;
    default:
        return DefWindowProc(hWnd, message, wParam, lParam);
    }
}
break;

case WM_PAINT:
{
    PAINTSTRUCT ps;
    HDC hdc = BeginPaint(hWnd, &ps);
    PaintMainChrome(hWnd, hdc);
    EndPaint(hWnd, &ps);
}
break;

case WM_DESTROY:
    g_wingPanel.reset();
    g_grid.reset();
    if (g_uiFont) DeleteObject(g_uiFont);
    if (g_uiBoldFont) DeleteObject(g_uiBoldFont);
    if (g_actionBarBrush) DeleteObject(g_actionBarBrush);
    PostQuitMessage(0);
    break;

default:
    return DefWindowProc(hWnd, message, wParam, lParam);
}
return 0;
}

INT_PTR CALLBACK About(HWND hDlg, UINT message, WPARAM wParam, LPARAM lParam)
{
UNREFERENCED_PARAMETER(lParam);
switch (message)
{
case WM_INITDIALOG:
    return (INT_PTR)TRUE;

case WM_COMMAND:
    if (LOWORD(wParam) == IDOK || LOWORD(wParam) == IDCANCEL)
    {
        EndDialog(hDlg, LOWORD(wParam));
        return (INT_PTR)TRUE;
    }
    break;
}
return (INT_PTR)FALSE;
}