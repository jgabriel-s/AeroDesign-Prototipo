#include "SpreadsheetGrid.h"

#include <commctrl.h>
#include <windowsx.h>

#include <algorithm>
#include <cwctype>

#pragma comment(lib, "Comctl32.lib")

namespace {

constexpr wchar_t kGridClassName[] = L"AeroSpreadsheetGridClass";
constexpr int kInlineEditId = 1001;
constexpr int kResizeHitMargin = 4;

constexpr int kCtxUpdateOne = 3001;
constexpr int kCtxUpdateAll = 3002;
constexpr int kCtxCopy = 3003;
constexpr int kCtxClear = 3004;

// Excel-inspired modern palette
constexpr COLORREF kColorBg = RGB(255, 255, 255);
constexpr COLORREF kColorFixedCellBg = RGB(247, 248, 250);
constexpr COLORREF kColorMismatchBg = RGB(255, 243, 176);       // Yellow warning fill
constexpr COLORREF kColorMismatchAccent = RGB(217, 119, 6);     // Amber accent
constexpr COLORREF kColorBadgeBg = RGB(253, 230, 138);          // Badge fill
constexpr COLORREF kColorHeaderBg = RGB(243, 243, 243);
constexpr COLORREF kColorHeaderActiveBg = RGB(226, 239, 218);
constexpr COLORREF kColorHeaderText = RGB(68, 68, 68);
constexpr COLORREF kColorHeaderActiveText = RGB(33, 115, 70);
constexpr COLORREF kColorHeaderBorder = RGB(204, 204, 204);
constexpr COLORREF kColorGridLine = RGB(217, 217, 217);
constexpr COLORREF kColorSelectionBg = RGB(232, 245, 233);
constexpr COLORREF kColorExcelGreen = RGB(33, 115, 70);
constexpr COLORREF kColorFixedText = RGB(45, 45, 48);
constexpr COLORREF kColorValueText = RGB(20, 20, 20);

int ClampScroll(int pos, int maxTotal, int viewSize) {
    int maxScroll = std::max(0, maxTotal - viewSize);
    return std::clamp(pos, 0, maxScroll);
}

} // namespace

SpreadsheetGrid::SpreadsheetGrid() = default;

SpreadsheetGrid::~SpreadsheetGrid() {
    if (fontRegular_) DeleteObject(fontRegular_);
    if (fontBold_) DeleteObject(fontBold_);
    if (fontBadge_) DeleteObject(fontBadge_);
}

ATOM SpreadsheetGrid::RegisterGridClass(HINSTANCE hInstance) {
    WNDCLASSEXW wc = {};
    wc.cbSize = sizeof(wc);
    wc.style = CS_DBLCLKS | CS_HREDRAW | CS_VREDRAW;
    wc.lpfnWndProc = SpreadsheetGrid::WndProc;
    wc.hInstance = hInstance;
    wc.hCursor = LoadCursor(nullptr, IDC_ARROW);
    wc.hbrBackground = nullptr;
    wc.lpszClassName = kGridClassName;
    return RegisterClassExW(&wc);
}

bool SpreadsheetGrid::Create(HWND parent, HINSTANCE hInstance, int x, int y, int width, int height) {
    hInstance_ = hInstance;
    RegisterGridClass(hInstance);

    hwnd_ = CreateWindowExW(
        0,
        kGridClassName,
        L"",
        WS_CHILD | WS_VISIBLE | WS_HSCROLL | WS_VSCROLL | WS_TABSTOP | WS_CLIPCHILDREN,
        x, y, width, height,
        parent,
        nullptr,
        hInstance,
        this);

    return hwnd_ != nullptr;
}

LRESULT CALLBACK SpreadsheetGrid::WndProc(HWND hwnd, UINT msg, WPARAM wParam, LPARAM lParam) {
    SpreadsheetGrid* self = nullptr;
    if (msg == WM_NCCREATE) {
        auto* cs = reinterpret_cast<CREATESTRUCTW*>(lParam);
        self = static_cast<SpreadsheetGrid*>(cs->lpCreateParams);
        SetWindowLongPtrW(hwnd, GWLP_USERDATA, reinterpret_cast<LONG_PTR>(self));
        self->hwnd_ = hwnd;
    } else {
        self = reinterpret_cast<SpreadsheetGrid*>(GetWindowLongPtrW(hwnd, GWLP_USERDATA));
    }

    if (self) {
        return self->HandleMessage(msg, wParam, lParam);
    }
    return DefWindowProcW(hwnd, msg, wParam, lParam);
}

LRESULT CALLBACK SpreadsheetGrid::InlineEditSubclassProc(
    HWND hwnd, UINT msg, WPARAM wParam, LPARAM lParam, UINT_PTR uIdSubclass, DWORD_PTR dwRefData) {
    auto* grid = reinterpret_cast<SpreadsheetGrid*>(dwRefData);

    if (msg == WM_KEYDOWN) {
        bool shift = (GetKeyState(VK_SHIFT) & 0x8000) != 0;
        switch (wParam) {
        case VK_RETURN:
            grid->CommitInlineEdit(shift ? -1 : 1, 0);
            return 0;
        case VK_TAB:
            grid->CommitInlineEdit(0, shift ? -1 : 1);
            return 0;
        case VK_ESCAPE:
            grid->CancelInlineEdit();
            return 0;
        default:
            break;
        }
    } else if (msg == WM_CHAR && (wParam == L'\r' || wParam == L'\t' || wParam == 27)) {
        return 0;
    } else if (msg == WM_KILLFOCUS) {
        if (grid->isEditing_) {
            grid->CommitInlineEdit(0, 0);
        }
    } else if (msg == WM_NCDESTROY) {
        RemoveWindowSubclass(hwnd, InlineEditSubclassProc, uIdSubclass);
    }

    return DefSubclassProc(hwnd, msg, wParam, lParam);
}

LRESULT SpreadsheetGrid::HandleMessage(UINT msg, WPARAM wParam, LPARAM lParam) {
    switch (msg) {
    case WM_CREATE:
        OnCreate();
        return 0;
    case WM_SIZE:
        OnSize(LOWORD(lParam), HIWORD(lParam));
        return 0;
    case WM_ERASEBKGND:
        return 1;
    case WM_PAINT:
        OnPaint();
        return 0;
    case WM_LBUTTONDOWN:
        OnLButtonDown(GET_X_LPARAM(lParam), GET_Y_LPARAM(lParam), wParam);
        return 0;
    case WM_RBUTTONUP:
        OnRButtonUp(GET_X_LPARAM(lParam), GET_Y_LPARAM(lParam));
        return 0;
    case WM_LBUTTONDBLCLK:
        OnLButtonDblClk(GET_X_LPARAM(lParam), GET_Y_LPARAM(lParam));
        return 0;
    case WM_MOUSEMOVE:
        OnMouseMove(GET_X_LPARAM(lParam), GET_Y_LPARAM(lParam));
        return 0;
    case WM_LBUTTONUP:
        OnLButtonUp(GET_X_LPARAM(lParam), GET_Y_LPARAM(lParam));
        return 0;
    case WM_SETCURSOR:
        if (LOWORD(lParam) == HTCLIENT) {
            POINT pt;
            GetCursorPos(&pt);
            ScreenToClient(hwnd_, &pt);
            OnSetCursor(pt.x, pt.y);
            return TRUE;
        }
        break;
    case WM_KEYDOWN:
        OnKeyDown(wParam);
        return 0;
    case WM_CHAR:
        OnChar(static_cast<wchar_t>(wParam));
        return 0;
    case WM_HSCROLL:
        OnHScroll(wParam);
        return 0;
    case WM_VSCROLL:
        OnVScroll(wParam);
        return 0;
    case WM_MOUSEWHEEL:
        OnMouseWheel(GET_WHEEL_DELTA_WPARAM(wParam), GET_KEYSTATE_WPARAM(wParam));
        return 0;
    case WM_MOUSEHWHEEL:
        scrollX_ = ClampScroll(scrollX_ + GET_WHEEL_DELTA_WPARAM(wParam) / 2, TotalContentWidth(), std::max(1, clientW_ - rowHeaderWidth_));
        UpdateScrollBars();
        InvalidateRect(hwnd_, nullptr, FALSE);
        return 0;
    case WM_GETDLGCODE:
        return DLGC_WANTALLKEYS | DLGC_WANTARROWS | DLGC_WANTTAB;
    default:
        break;
    }
    return DefWindowProcW(hwnd_, msg, wParam, lParam);
}

void SpreadsheetGrid::OnCreate() {
    fontRegular_ = CreateFontW(
        -15, 0, 0, 0, FW_NORMAL, FALSE, FALSE, FALSE,
        DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS, CLEARTYPE_QUALITY,
        DEFAULT_PITCH | FF_DONTCARE, L"Segoe UI");

    fontBold_ = CreateFontW(
        -15, 0, 0, 0, FW_SEMIBOLD, FALSE, FALSE, FALSE,
        DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS, CLEARTYPE_QUALITY,
        DEFAULT_PITCH | FF_DONTCARE, L"Segoe UI");

    fontBadge_ = CreateFontW(
        -13, 0, 0, 0, FW_BOLD, FALSE, FALSE, FALSE,
        DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS, CLEARTYPE_QUALITY,
        DEFAULT_PITCH | FF_DONTCARE, L"Segoe UI");
}

void SpreadsheetGrid::OnSize(int width, int height) {
    clientW_ = width;
    clientH_ = height;
    scrollX_ = ClampScroll(scrollX_, TotalContentWidth(), std::max(1, clientW_ - rowHeaderWidth_));
    scrollY_ = ClampScroll(scrollY_, TotalContentHeight(), std::max(1, clientH_ - colHeaderHeight_));
    UpdateScrollBars();
}

void SpreadsheetGrid::OnPaint() {
    PAINTSTRUCT ps;
    HDC hdc = BeginPaint(hwnd_, &ps);

    RECT rc;
    GetClientRect(hwnd_, &rc);
    int w = rc.right - rc.left;
    int h = rc.bottom - rc.top;

    if (w > 0 && h > 0) {
        HDC memDC = CreateCompatibleDC(hdc);
        HBITMAP memBmp = CreateCompatibleBitmap(hdc, w, h);
        HGDIOBJ oldBmp = SelectObject(memDC, memBmp);

        PaintGrid(memDC, rc);
        BitBlt(hdc, 0, 0, w, h, memDC, 0, 0, SRCCOPY);

        SelectObject(memDC, oldBmp);
        DeleteObject(memBmp);
        DeleteDC(memDC);
    }

    EndPaint(hwnd_, &ps);
}

RECT SpreadsheetGrid::GetUpdateBadgeRect(int row) const {
    RECT cell = GetCellRect(row, SpreadsheetModel::kColValue);
    int bw = 20;
    int bh = std::max(14, static_cast<int>(cell.bottom - cell.top) - 6);
    int top = cell.top + ((cell.bottom - cell.top) - bh) / 2;
    return {cell.left + 4, top, cell.left + 4 + bw, top + bh};
}

void SpreadsheetGrid::PaintGrid(HDC hdc, const RECT& clientRect) {
    HBRUSH bgBrush = CreateSolidBrush(kColorBg);
    HBRUSH fixedBrush = CreateSolidBrush(kColorFixedCellBg);
    HBRUSH mismatchBrush = CreateSolidBrush(kColorMismatchBg);
    HBRUSH badgeBrush = CreateSolidBrush(kColorBadgeBg);
    HBRUSH headerBrush = CreateSolidBrush(kColorHeaderBg);
    HBRUSH headerActiveBrush = CreateSolidBrush(kColorHeaderActiveBg);
    HBRUSH selBrush = CreateSolidBrush(kColorSelectionBg);
    HBRUSH greenBrush = CreateSolidBrush(kColorExcelGreen);

    HPEN gridPen = CreatePen(PS_SOLID, 1, kColorGridLine);
    HPEN amberPen = CreatePen(PS_SOLID, 1, kColorMismatchAccent);
    HPEN headerBorderPen = CreatePen(PS_SOLID, 1, kColorHeaderBorder);
    HPEN greenPen2 = CreatePen(PS_SOLID, 2, kColorExcelGreen);

    FillRect(hdc, &clientRect, bgBrush);
    SetBkMode(hdc, TRANSPARENT);

    CellRange sel = SelectionRange();

    int firstCol = 0;
    int xAccum = 0;
    while (firstCol < model_.ColCount() && xAccum + model_.GetColWidth(firstCol) <= scrollX_) {
        xAccum += model_.GetColWidth(firstCol);
        ++firstCol;
    }

    int firstRow = 0;
    int yAccum = 0;
    while (firstRow < model_.RowCount() && yAccum + model_.GetRowHeight(firstRow) <= scrollY_) {
        yAccum += model_.GetRowHeight(firstRow);
        ++firstRow;
    }

    HGDIOBJ oldFont = SelectObject(hdc, fontRegular_);
    HPEN oldPen = static_cast<HPEN>(SelectObject(hdc, gridPen));

    // 1. Draw cells
    int y = colHeaderHeight_ + (yAccum - scrollY_);
    for (int r = firstRow; r < model_.RowCount() && y < clientRect.bottom; ++r) {
        int rh = model_.GetRowHeight(r);
        int x = rowHeaderWidth_ + (xAccum - scrollX_);

        for (int c = firstCol; c < model_.ColCount() && x < clientRect.right; ++c) {
            int cw = model_.GetColWidth(c);
            RECT cellRect{x, y, x + cw, y + rh};

            CellDisplay disp = model_.GetDisplay(r, c);
            bool isSelected = sel.Contains(r, c);
            bool isActive = (r == active_.row && c == active_.col);

            if (disp.hasMismatch) {
                FillRect(hdc, &cellRect, mismatchBrush);
            } else if (isSelected && !isActive) {
                FillRect(hdc, &cellRect, selBrush);
            } else if (c == SpreadsheetModel::kColMeasure) {
                FillRect(hdc, &cellRect, fixedBrush);
            }

            SelectObject(hdc, gridPen);
            MoveToEx(hdc, cellRect.right - 1, cellRect.top, nullptr);
            LineTo(hdc, cellRect.right - 1, cellRect.bottom);
            MoveToEx(hdc, cellRect.left, cellRect.bottom - 1, nullptr);
            LineTo(hdc, cellRect.right, cellRect.bottom - 1);

            if (!(isEditing_ && isActive)) {
                int leftTextPad = 8;
                if (disp.hasMismatch && cw > 48) {
                    RECT badgeRc = GetUpdateBadgeRect(r);
                    FillRect(hdc, &badgeRc, badgeBrush);
                    SelectObject(hdc, amberPen);
                    SelectObject(hdc, GetStockObject(NULL_BRUSH));
                    Rectangle(hdc, badgeRc.left, badgeRc.top, badgeRc.right, badgeRc.bottom);

                    SelectObject(hdc, fontBadge_);
                    SetTextColor(hdc, RGB(146, 64, 14));
                    DrawTextW(hdc, L"↻", 1, &badgeRc, DT_CENTER | DT_VCENTER | DT_SINGLELINE);
                    SelectObject(hdc, fontRegular_);
                    leftTextPad = (badgeRc.right - cellRect.left) + 4;
                }

                if (!disp.text.empty()) {
                    RECT textRect{cellRect.left + leftTextPad, cellRect.top + 2, cellRect.right - 8, cellRect.bottom - 2};
                    DrawCellText(hdc, textRect, disp);
                }
            }

            x += cw;
        }
        y += rh;
    }

    // 2. Selection border
    if (model_.RowCount() > 0 && model_.ColCount() > 0) {
        RECT selBounds{
            ColLeftX(sel.startCol),
            RowTopY(sel.startRow),
            ColLeftX(sel.endCol) + model_.GetColWidth(sel.endCol),
            RowTopY(sel.endRow) + model_.GetRowHeight(sel.endRow)
        };

        HRGN cellsClip = CreateRectRgn(rowHeaderWidth_, colHeaderHeight_, clientRect.right, clientRect.bottom);
        SelectClipRgn(hdc, cellsClip);

        SelectObject(hdc, greenPen2);
        SelectObject(hdc, GetStockObject(NULL_BRUSH));
        Rectangle(hdc, selBounds.left, selBounds.top, selBounds.right, selBounds.bottom);

        RECT handle{selBounds.right - 4, selBounds.bottom - 4, selBounds.right + 2, selBounds.bottom + 2};
        FillRect(hdc, &handle, greenBrush);

        SelectClipRgn(hdc, nullptr);
        DeleteObject(cellsClip);
    }

    // 3. Column headers
    {
        RECT hdrBgRect{rowHeaderWidth_, 0, clientRect.right, colHeaderHeight_};
        FillRect(hdc, &hdrBgRect, headerBrush);

        HRGN colClip = CreateRectRgn(rowHeaderWidth_, 0, clientRect.right, colHeaderHeight_);
        SelectClipRgn(hdc, colClip);

        int x = rowHeaderWidth_ + (xAccum - scrollX_);
        for (int c = firstCol; c < model_.ColCount() && x < clientRect.right; ++c) {
            int cw = model_.GetColWidth(c);
            RECT cell{x, 0, x + cw, colHeaderHeight_};
            bool colActive = (c >= sel.startCol && c <= sel.endCol);

            if (colActive) {
                FillRect(hdc, &cell, headerActiveBrush);
            }

            SelectObject(hdc, headerBorderPen);
            MoveToEx(hdc, cell.right - 1, cell.top, nullptr);
            LineTo(hdc, cell.right - 1, cell.bottom);
            MoveToEx(hdc, cell.left, cell.bottom - 1, nullptr);
            LineTo(hdc, cell.right, cell.bottom - 1);

            if (colActive) {
                SelectObject(hdc, greenPen2);
                MoveToEx(hdc, cell.left, cell.bottom - 1, nullptr);
                LineTo(hdc, cell.right, cell.bottom - 1);
            }

            SelectObject(hdc, colActive ? fontBold_ : fontRegular_);
            SetTextColor(hdc, colActive ? kColorHeaderActiveText : kColorHeaderText);
            std::wstring label = model_.GetColHeaderText(c);
            DrawTextW(hdc, label.c_str(), static_cast<int>(label.size()), &cell,
                      DT_CENTER | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);

            x += cw;
        }

        SelectClipRgn(hdc, nullptr);
        DeleteObject(colClip);
    }

    // 4. Row headers
    {
        RECT rowBgRect{0, colHeaderHeight_, rowHeaderWidth_, clientRect.bottom};
        FillRect(hdc, &rowBgRect, headerBrush);

        HRGN rowClip = CreateRectRgn(0, colHeaderHeight_, rowHeaderWidth_, clientRect.bottom);
        SelectClipRgn(hdc, rowClip);

        int ry = colHeaderHeight_ + (yAccum - scrollY_);
        for (int r = firstRow; r < model_.RowCount() && ry < clientRect.bottom; ++r) {
            int rh = model_.GetRowHeight(r);
            RECT cell{0, ry, rowHeaderWidth_, ry + rh};
            bool rowActive = (r >= sel.startRow && r <= sel.endRow);

            if (rowActive) {
                FillRect(hdc, &cell, headerActiveBrush);
            }

            SelectObject(hdc, headerBorderPen);
            MoveToEx(hdc, cell.left, cell.bottom - 1, nullptr);
            LineTo(hdc, cell.right, cell.bottom - 1);
            MoveToEx(hdc, cell.right - 1, cell.top, nullptr);
            LineTo(hdc, cell.right - 1, cell.bottom);

            if (rowActive) {
                SelectObject(hdc, greenPen2);
                MoveToEx(hdc, cell.right - 1, cell.top, nullptr);
                LineTo(hdc, cell.right - 1, cell.bottom);
            }

            SelectObject(hdc, rowActive ? fontBold_ : fontRegular_);
            SetTextColor(hdc, rowActive ? kColorHeaderActiveText : kColorHeaderText);
            std::wstring label = std::to_wstring(r + 1);
            DrawTextW(hdc, label.c_str(), static_cast<int>(label.size()), &cell,
                      DT_CENTER | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);

            ry += rh;
        }

        SelectClipRgn(hdc, nullptr);
        DeleteObject(rowClip);
    }

    // 5. Top-left select-all corner
    {
        RECT corner{0, 0, rowHeaderWidth_, colHeaderHeight_};
        FillRect(hdc, &corner, headerBrush);
        SelectObject(hdc, headerBorderPen);
        MoveToEx(hdc, corner.right - 1, 0, nullptr);
        LineTo(hdc, corner.right - 1, corner.bottom);
        MoveToEx(hdc, 0, corner.bottom - 1, nullptr);
        LineTo(hdc, corner.right, corner.bottom - 1);

        POINT tri[3] = {
            {rowHeaderWidth_ - 5, colHeaderHeight_ - 13},
            {rowHeaderWidth_ - 5, colHeaderHeight_ - 5},
            {rowHeaderWidth_ - 13, colHeaderHeight_ - 5}
        };
        HBRUSH triBrush = CreateSolidBrush(RGB(178, 178, 178));
        HPEN nullPen = CreatePen(PS_NULL, 0, 0);
        HGDIOBJ prevBrush = SelectObject(hdc, triBrush);
        SelectObject(hdc, nullPen);
        Polygon(hdc, tri, 3);
        SelectObject(hdc, prevBrush);
        DeleteObject(triBrush);
        DeleteObject(nullPen);
    }

    SelectObject(hdc, oldFont);
    SelectObject(hdc, oldPen);

    DeleteObject(bgBrush);
    DeleteObject(fixedBrush);
    DeleteObject(mismatchBrush);
    DeleteObject(badgeBrush);
    DeleteObject(headerBrush);
    DeleteObject(headerActiveBrush);
    DeleteObject(selBrush);
    DeleteObject(greenBrush);
    DeleteObject(gridPen);
    DeleteObject(amberPen);
    DeleteObject(headerBorderPen);
    DeleteObject(greenPen2);
}

void SpreadsheetGrid::DrawCellText(HDC hdc, const RECT& rect, const CellDisplay& disp) {
    SetTextColor(hdc, disp.hasMismatch ? RGB(146, 64, 14) : (disp.isFixed ? kColorFixedText : kColorValueText));
    UINT align = disp.isNumeric ? DT_RIGHT : DT_LEFT;
    RECT drawRc = rect;
    DrawTextW(hdc, disp.text.c_str(), static_cast<int>(disp.text.size()), &drawRc,
              align | DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS | DT_NOPREFIX);
}

int SpreadsheetGrid::TotalContentWidth() const {
    int sum = 0;
    for (int c = 0; c < model_.ColCount(); ++c) {
        sum += model_.GetColWidth(c);
    }
    return sum;
}

int SpreadsheetGrid::TotalContentHeight() const {
    int sum = 0;
    for (int r = 0; r < model_.RowCount(); ++r) {
        sum += model_.GetRowHeight(r);
    }
    return sum;
}

int SpreadsheetGrid::ColLeftX(int col) const {
    int x = rowHeaderWidth_ - scrollX_;
    for (int c = 0; c < col; ++c) {
        x += model_.GetColWidth(c);
    }
    return x;
}

int SpreadsheetGrid::RowTopY(int row) const {
    int y = colHeaderHeight_ - scrollY_;
    for (int r = 0; r < row; ++r) {
        y += model_.GetRowHeight(r);
    }
    return y;
}

RECT SpreadsheetGrid::GetCellRect(int row, int col) const {
    int x = ColLeftX(col);
    int y = RowTopY(row);
    return {x, y, x + model_.GetColWidth(col), y + model_.GetRowHeight(row)};
}

void SpreadsheetGrid::UpdateScrollBars() {
    int viewW = std::max(1, clientW_ - rowHeaderWidth_);
    int viewH = std::max(1, clientH_ - colHeaderHeight_);

    SCROLLINFO si = {};
    si.cbSize = sizeof(si);
    si.fMask = SIF_RANGE | SIF_PAGE | SIF_POS;

    si.nMin = 0;
    si.nMax = std::max(0, TotalContentWidth() - 1);
    si.nPage = static_cast<UINT>(viewW);
    si.nPos = scrollX_;
    SetScrollInfo(hwnd_, SB_HORZ, &si, TRUE);

    si.nMin = 0;
    si.nMax = std::max(0, TotalContentHeight() - 1);
    si.nPage = static_cast<UINT>(viewH);
    si.nPos = scrollY_;
    SetScrollInfo(hwnd_, SB_VERT, &si, TRUE);
}

void SpreadsheetGrid::EnsureCellVisible(int row, int col) {
    int left = ColLeftX(col);
    int right = left + model_.GetColWidth(col);
    int top = RowTopY(row);
    int bottom = top + model_.GetRowHeight(row);

    if (left < rowHeaderWidth_) {
        scrollX_ -= (rowHeaderWidth_ - left);
    } else if (right > clientW_) {
        scrollX_ += (right - clientW_);
    }

    if (top < colHeaderHeight_) {
        scrollY_ -= (colHeaderHeight_ - top);
    } else if (bottom > clientH_) {
        scrollY_ += (bottom - clientH_);
    }

    scrollX_ = ClampScroll(scrollX_, TotalContentWidth(), std::max(1, clientW_ - rowHeaderWidth_));
    scrollY_ = ClampScroll(scrollY_, TotalContentHeight(), std::max(1, clientH_ - colHeaderHeight_));
    UpdateScrollBars();
}

bool SpreadsheetGrid::HitTestColDivider(int x, int y, int& outCol) const {
    if (y < 0 || y >= colHeaderHeight_ || x < rowHeaderWidth_) return false;
    int cx = rowHeaderWidth_ - scrollX_;
    for (int c = 0; c < model_.ColCount(); ++c) {
        cx += model_.GetColWidth(c);
        if (std::abs(x - cx) <= kResizeHitMargin) {
            outCol = c;
            return true;
        }
        if (cx > x + kResizeHitMargin) break;
    }
    return false;
}

bool SpreadsheetGrid::HitTestRowDivider(int x, int y, int& outRow) const {
    if (x < 0 || x >= rowHeaderWidth_ || y < colHeaderHeight_) return false;
    int ry = colHeaderHeight_ - scrollY_;
    for (int r = 0; r < model_.RowCount(); ++r) {
        ry += model_.GetRowHeight(r);
        if (std::abs(y - ry) <= kResizeHitMargin) {
            outRow = r;
            return true;
        }
        if (ry > y + kResizeHitMargin) break;
    }
    return false;
}

int SpreadsheetGrid::HitTestColHeader(int x) const {
    int cx = rowHeaderWidth_ - scrollX_;
    for (int c = 0; c < model_.ColCount(); ++c) {
        int nextX = cx + model_.GetColWidth(c);
        if (x >= cx && x < nextX) return c;
        cx = nextX;
    }
    return std::clamp(x < rowHeaderWidth_ ? 0 : model_.ColCount() - 1, 0, model_.ColCount() - 1);
}

int SpreadsheetGrid::HitTestRowHeader(int y) const {
    int ry = colHeaderHeight_ - scrollY_;
    for (int r = 0; r < model_.RowCount(); ++r) {
        int nextY = ry + model_.GetRowHeight(r);
        if (y >= ry && y < nextY) return r;
        ry = nextY;
    }
    return std::clamp(y < colHeaderHeight_ ? 0 : model_.RowCount() - 1, 0, model_.RowCount() - 1);
}

bool SpreadsheetGrid::HitTestCell(int x, int y, int& outRow, int& outCol) const {
    if (x < rowHeaderWidth_ || y < colHeaderHeight_) return false;
    int cx = rowHeaderWidth_ - scrollX_;
    if (x >= cx + TotalContentWidth()) return false;
    int ry = colHeaderHeight_ - scrollY_;
    if (y >= ry + TotalContentHeight()) return false;

    outCol = HitTestColHeader(x);
    outRow = HitTestRowHeader(y);
    return true;
}

bool SpreadsheetGrid::HitTestUpdateBadge(int x, int y, int& outRow) const {
    int r = 0, c = 0;
    if (!HitTestCell(x, y, r, c)) return false;
    if (c != SpreadsheetModel::kColValue) return false;
    if (!model_.HasMismatch(model_.ActiveAreaIndex(), r)) return false;

    RECT badge = GetUpdateBadgeRect(r);
    POINT pt{x, y};
    if (PtInRect(&badge, pt)) {
        outRow = r;
        return true;
    }
    return false;
}

void SpreadsheetGrid::AutoFitColumn(int col) {
    HDC hdc = GetDC(hwnd_);
    HGDIOBJ oldFont = SelectObject(hdc, fontRegular_);
    int maxW = 120;
    std::wstring hdr = model_.GetColHeaderText(col);
    SIZE hdrSz = {};
    GetTextExtentPoint32W(hdc, hdr.c_str(), static_cast<int>(hdr.size()), &hdrSz);
    maxW = std::max(maxW, static_cast<int>(hdrSz.cx) + 24);

    for (int r = 0; r < model_.RowCount(); ++r) {
        CellDisplay disp = model_.GetDisplay(r, col);
        if (disp.text.empty()) continue;
        SIZE sz = {};
        GetTextExtentPoint32W(hdc, disp.text.c_str(), static_cast<int>(disp.text.size()), &sz);
        maxW = std::max(maxW, static_cast<int>(sz.cx) + 32);
    }
    SelectObject(hdc, oldFont);
    ReleaseDC(hwnd_, hdc);

    model_.SetColWidth(col, maxW);
    UpdateScrollBars();
    InvalidateRect(hwnd_, nullptr, FALSE);
}

void SpreadsheetGrid::OnSetCursor(int x, int y) {
    int idx = -1;
    if (HitTestColDivider(x, y, idx)) {
        SetCursor(LoadCursor(nullptr, IDC_SIZEWE));
    } else if (HitTestRowDivider(x, y, idx)) {
        SetCursor(LoadCursor(nullptr, IDC_SIZENS));
    } else if (HitTestUpdateBadge(x, y, idx)) {
        SetCursor(LoadCursor(nullptr, IDC_HAND));
    } else if (x >= rowHeaderWidth_ && y >= colHeaderHeight_) {
        int r = 0, c = 0;
        if (HitTestCell(x, y, r, c) && model_.IsCellEditable(r, c)) {
            SetCursor(LoadCursor(nullptr, IDC_IBEAM));
        } else {
            SetCursor(LoadCursor(nullptr, IDC_ARROW));
        }
    } else {
        SetCursor(LoadCursor(nullptr, IDC_ARROW));
    }
}

void SpreadsheetGrid::OnLButtonDown(int x, int y, WPARAM keys) {
    if (isEditing_) {
        CommitInlineEdit(0, 0);
    }
    SetFocus(hwnd_);

    int idx = -1;
    if (HitTestColDivider(x, y, idx)) {
        dragMode_ = DragMode::ResizingCol;
        resizeIndex_ = idx;
        resizeStartPos_ = x;
        resizeStartSize_ = model_.GetColWidth(idx);
        SetCapture(hwnd_);
        return;
    }
    if (HitTestRowDivider(x, y, idx)) {
        dragMode_ = DragMode::ResizingRow;
        resizeIndex_ = idx;
        resizeStartPos_ = y;
        resizeStartSize_ = model_.GetRowHeight(idx);
        SetCapture(hwnd_);
        return;
    }

    int badgeRow = -1;
    if (HitTestUpdateBadge(x, y, badgeRow)) {
        SelectCell(badgeRow, SpreadsheetModel::kColValue, false);
        UpdateMismatchAtRow(badgeRow);
        return;
    }

    bool shift = (keys & MK_SHIFT) != 0;

    if (x < rowHeaderWidth_ && y < colHeaderHeight_) {
        statusMessage_.clear();
        active_ = {0, 0};
        anchor_ = {0, 0};
        focus_ = {model_.RowCount() - 1, model_.ColCount() - 1};
        InvalidateRect(hwnd_, nullptr, FALSE);
        NotifyStateChanged();
        return;
    }

    if (y < colHeaderHeight_ && x >= rowHeaderWidth_) {
        statusMessage_.clear();
        int col = HitTestColHeader(x);
        if (shift) {
            focus_ = {model_.RowCount() - 1, col};
        } else {
            active_ = {0, col};
            anchor_ = {0, col};
            focus_ = {model_.RowCount() - 1, col};
        }
        dragMode_ = DragMode::SelectingCols;
        SetCapture(hwnd_);
        InvalidateRect(hwnd_, nullptr, FALSE);
        NotifyStateChanged();
        return;
    }

    if (x < rowHeaderWidth_ && y >= colHeaderHeight_) {
        statusMessage_.clear();
        int row = HitTestRowHeader(y);
        if (shift) {
            focus_ = {row, model_.ColCount() - 1};
        } else {
            active_ = {row, SpreadsheetModel::kColValue};
            anchor_ = {row, 0};
            focus_ = {row, model_.ColCount() - 1};
        }
        dragMode_ = DragMode::SelectingRows;
        SetCapture(hwnd_);
        UpdateMismatchStatusForActive();
        InvalidateRect(hwnd_, nullptr, FALSE);
        NotifyStateChanged();
        return;
    }

    int row = 0, col = 0;
    if (HitTestCell(x, y, row, col)) {
        SelectCell(row, col, shift);
        dragMode_ = DragMode::SelectingCells;
        SetCapture(hwnd_);
    }
}

void SpreadsheetGrid::OnRButtonUp(int x, int y) {
    int row = 0, col = 0;
    if (!HitTestCell(x, y, row, col)) return;

    SelectCell(row, col, false);

    HMENU menu = CreatePopupMenu();
    if (!menu) return;

    int areaIdx = model_.ActiveAreaIndex();
    double expected = 0.0;
    bool hasMismatch = model_.GetMismatchExpected(areaIdx, row, expected);
    int totalMismatches = model_.TotalMismatchCount();

    if (hasMismatch) {
        std::wstring label = L"Atualizar este campo para " + SpreadsheetModel::FormatDouble(expected);
        AppendMenuW(menu, MF_STRING, kCtxUpdateOne, label.c_str());
    }
    if (totalMismatches > 0) {
        std::wstring label = L"Atualizar todos os campos (" + std::to_wstring(totalMismatches) + L")";
        AppendMenuW(menu, MF_STRING, kCtxUpdateAll, label.c_str());
    }
    if (hasMismatch || totalMismatches > 0) {
        AppendMenuW(menu, MF_SEPARATOR, 0, nullptr);
    }

    AppendMenuW(menu, MF_STRING, kCtxCopy, L"Copiar\tCtrl+C");
    if (model_.IsCellEditable(row, col)) {
        AppendMenuW(menu, MF_STRING, kCtxClear, L"Limpar\tDel");
    }

    POINT pt{x, y};
    ClientToScreen(hwnd_, &pt);
    int cmd = TrackPopupMenu(menu, TPM_RETURNCMD | TPM_RIGHTBUTTON, pt.x, pt.y, 0, hwnd_, nullptr);
    DestroyMenu(menu);

    switch (cmd) {
    case kCtxUpdateOne:
        UpdateMismatchAtRow(row);
        break;
    case kCtxUpdateAll:
        UpdateAllMismatches();
        break;
    case kCtxCopy:
        CopySelection();
        break;
    case kCtxClear:
        ClearSelection();
        break;
    default:
        break;
    }
}

void SpreadsheetGrid::OnLButtonDblClk(int x, int y) {
    int idx = -1;
    if (HitTestColDivider(x, y, idx)) {
        AutoFitColumn(idx);
        return;
    }

    int badgeRow = -1;
    if (HitTestUpdateBadge(x, y, badgeRow)) {
        UpdateMismatchAtRow(badgeRow);
        return;
    }

    int row = 0, col = 0;
    if (HitTestCell(x, y, row, col)) {
        SelectCell(row, col, false);
        if (model_.IsCellEditable(row, col)) {
            BeginInlineEdit(model_.GetRaw(row, col), true);
        } else {
            statusMessage_ = L"Coluna A é fixa (somente leitura). Edite os valores na Coluna B.";
            MessageBeep(MB_OK);
            NotifyStateChanged();
        }
    }
}

void SpreadsheetGrid::OnMouseMove(int x, int y) {
    if (dragMode_ == DragMode::None) return;

    if (dragMode_ == DragMode::ResizingCol) {
        int delta = x - resizeStartPos_;
        model_.SetColWidth(resizeIndex_, resizeStartSize_ + delta);
        UpdateScrollBars();
        InvalidateRect(hwnd_, nullptr, FALSE);
    } else if (dragMode_ == DragMode::ResizingRow) {
        int delta = y - resizeStartPos_;
        model_.SetRowHeight(resizeIndex_, resizeStartSize_ + delta);
        UpdateScrollBars();
        InvalidateRect(hwnd_, nullptr, FALSE);
    } else if (dragMode_ == DragMode::SelectingCells) {
        int col = HitTestColHeader(std::max(rowHeaderWidth_, x));
        int row = HitTestRowHeader(std::max(colHeaderHeight_, y));
        if (focus_.row != row || focus_.col != col) {
            focus_ = {row, col};
            EnsureCellVisible(row, col);
            InvalidateRect(hwnd_, nullptr, FALSE);
            NotifyStateChanged();
        }
    } else if (dragMode_ == DragMode::SelectingCols) {
        int col = HitTestColHeader(std::max(rowHeaderWidth_, x));
        if (focus_.col != col) {
            focus_ = {model_.RowCount() - 1, col};
            InvalidateRect(hwnd_, nullptr, FALSE);
            NotifyStateChanged();
        }
    } else if (dragMode_ == DragMode::SelectingRows) {
        int row = HitTestRowHeader(std::max(colHeaderHeight_, y));
        if (focus_.row != row) {
            focus_ = {row, model_.ColCount() - 1};
            InvalidateRect(hwnd_, nullptr, FALSE);
            NotifyStateChanged();
        }
    }
}

void SpreadsheetGrid::OnLButtonUp(int, int) {
    if (dragMode_ != DragMode::None) {
        dragMode_ = DragMode::None;
        ReleaseCapture();
    }
}

void SpreadsheetGrid::OnKeyDown(WPARAM vk) {
    bool ctrl = (GetKeyState(VK_CONTROL) & 0x8000) != 0;
    bool shift = (GetKeyState(VK_SHIFT) & 0x8000) != 0;

    if (ctrl) {
        switch (vk) {
        case 'C': CopySelection(); return;
        case 'X': CutSelection(); return;
        case 'V': PasteClipboard(); return;
        case 'Z': Undo(); return;
        case 'Y': Redo(); return;
        case 'A':
            statusMessage_.clear();
            active_ = {0, 0};
            anchor_ = {0, 0};
            focus_ = {model_.RowCount() - 1, model_.ColCount() - 1};
            InvalidateRect(hwnd_, nullptr, FALSE);
            NotifyStateChanged();
            return;
        default:
            break;
        }
    }

    int targetRow = shift ? focus_.row : active_.row;
    int targetCol = shift ? focus_.col : active_.col;

    switch (vk) {
    case VK_LEFT:
        SelectCell(targetRow, std::max(0, targetCol - 1), shift);
        break;
    case VK_RIGHT:
        SelectCell(targetRow, std::min(model_.ColCount() - 1, targetCol + 1), shift);
        break;
    case VK_UP:
        SelectCell(std::max(0, targetRow - 1), targetCol, shift);
        break;
    case VK_DOWN:
        SelectCell(std::min(model_.RowCount() - 1, targetRow + 1), targetCol, shift);
        break;
    case VK_TAB:
        SelectCell(active_.row, std::clamp(active_.col + (shift ? -1 : 1), 0, model_.ColCount() - 1), false);
        break;
    case VK_RETURN:
        SelectCell(std::clamp(active_.row + (shift ? -1 : 1), 0, model_.RowCount() - 1), active_.col, false);
        break;
    case VK_HOME:
        SelectCell(ctrl ? 0 : active_.row, 0, shift);
        break;
    case VK_F2:
        if (IsActiveCellEditable()) {
            BeginInlineEdit(model_.GetRaw(active_.row, active_.col), false);
        } else {
            statusMessage_ = L"Coluna A é fixa (somente leitura). Edite os valores na Coluna B.";
            MessageBeep(MB_OK);
            NotifyStateChanged();
        }
        break;
    case VK_DELETE:
        ClearSelection();
        break;
    case VK_BACK:
        if (IsActiveCellEditable()) {
            BeginInlineEdit(L"", false);
        } else {
            statusMessage_ = L"Coluna A é fixa (somente leitura).";
            MessageBeep(MB_OK);
            NotifyStateChanged();
        }
        break;
    default:
        break;
    }
}

void SpreadsheetGrid::OnChar(wchar_t ch) {
    if (isEditing_) return;
    if ((GetKeyState(VK_CONTROL) & 0x8000) != 0) return;
    if (ch < 32 || ch == 127) return;

    if (!IsActiveCellEditable()) {
        if (iswdigit(ch) || ch == L'-' || ch == L'+' || ch == L'.' || ch == L',') {
            SelectCell(active_.row, SpreadsheetModel::kColValue, false);
        } else {
            statusMessage_ = L"Coluna A é fixa (somente leitura). Edite os valores na Coluna B.";
            MessageBeep(MB_OK);
            NotifyStateChanged();
            return;
        }
    }

    std::wstring initial(1, ch);
    BeginInlineEdit(initial, false);
    if (inlineEdit_) {
        SendMessageW(inlineEdit_, EM_SETSEL, 1, 1);
    }
}

void SpreadsheetGrid::OnHScroll(WPARAM wParam) {
    SCROLLINFO si = {};
    si.cbSize = sizeof(si);
    si.fMask = SIF_ALL;
    GetScrollInfo(hwnd_, SB_HORZ, &si);

    int pos = si.nPos;
    switch (LOWORD(wParam)) {
    case SB_LINELEFT: pos -= 32; break;
    case SB_LINERIGHT: pos += 32; break;
    case SB_PAGELEFT: pos -= static_cast<int>(si.nPage); break;
    case SB_PAGERIGHT: pos += static_cast<int>(si.nPage); break;
    case SB_THUMBTRACK: pos = si.nTrackPos; break;
    default: break;
    }

    scrollX_ = ClampScroll(pos, TotalContentWidth(), std::max(1, clientW_ - rowHeaderWidth_));
    UpdateScrollBars();
    InvalidateRect(hwnd_, nullptr, FALSE);
}

void SpreadsheetGrid::OnVScroll(WPARAM wParam) {
    SCROLLINFO si = {};
    si.cbSize = sizeof(si);
    si.fMask = SIF_ALL;
    GetScrollInfo(hwnd_, SB_VERT, &si);

    int pos = si.nPos;
    switch (LOWORD(wParam)) {
    case SB_LINEUP: pos -= 24; break;
    case SB_LINEDOWN: pos += 24; break;
    case SB_PAGEUP: pos -= static_cast<int>(si.nPage); break;
    case SB_PAGEDOWN: pos += static_cast<int>(si.nPage); break;
    case SB_THUMBTRACK: pos = si.nTrackPos; break;
    default: break;
    }

    scrollY_ = ClampScroll(pos, TotalContentHeight(), std::max(1, clientH_ - colHeaderHeight_));
    UpdateScrollBars();
    InvalidateRect(hwnd_, nullptr, FALSE);
}

void SpreadsheetGrid::OnMouseWheel(short delta, WPARAM keys) {
    int step = -(delta / WHEEL_DELTA) * 48;
    if (keys & MK_SHIFT) {
        scrollX_ = ClampScroll(scrollX_ + step, TotalContentWidth(), std::max(1, clientW_ - rowHeaderWidth_));
    } else {
        scrollY_ = ClampScroll(scrollY_ + step, TotalContentHeight(), std::max(1, clientH_ - colHeaderHeight_));
    }
    UpdateScrollBars();
    InvalidateRect(hwnd_, nullptr, FALSE);
}

void SpreadsheetGrid::SwitchArea(int areaIndex) {
    if (isEditing_) {
        CommitInlineEdit(0, 0);
    }
    if (areaIndex < 0 || areaIndex >= model_.AreaCount()) return;

    model_.SetActiveArea(areaIndex);
    scrollX_ = 0;
    scrollY_ = 0;
    active_ = {0, SpreadsheetModel::kColValue};
    anchor_ = active_;
    focus_ = active_;
    UpdateMismatchStatusForActive();
    UpdateScrollBars();
    InvalidateRect(hwnd_, nullptr, FALSE);
    NotifyStateChanged();
}

CellRange SpreadsheetGrid::SelectionRange() const {
    return CellRange{anchor_.row, anchor_.col, focus_.row, focus_.col}.Normalized();
}

bool SpreadsheetGrid::IsActiveCellEditable() const {
    return model_.IsCellEditable(active_.row, active_.col);
}

bool SpreadsheetGrid::HasSelectedMismatch() const {
    return model_.HasMismatch(model_.ActiveAreaIndex(), active_.row);
}

std::wstring SpreadsheetGrid::CurrentFormulaText() const {
    return model_.GetRaw(active_.row, active_.col);
}

void SpreadsheetGrid::UpdateMismatchStatusForActive() {
    double expected = 0.0;
    if (model_.GetMismatchExpected(model_.ActiveAreaIndex(), active_.row, expected)) {
        std::wstring actualStr = model_.GetRaw(active_.row, SpreadsheetModel::kColValue);
        statusMessage_ = L"Divergência: atual = " + actualStr +
                         L"  |  calculado = " + SpreadsheetModel::FormatDouble(expected) +
                         L"  (clique em ↻ ou 'Atualizar Individual')";
    } else {
        statusMessage_.clear();
    }
}

void SpreadsheetGrid::SelectCell(int row, int col, bool extendSelection) {
    if (model_.RowCount() <= 0) return;
    row = std::clamp(row, 0, model_.RowCount() - 1);
    col = std::clamp(col, 0, model_.ColCount() - 1);

    if (extendSelection) {
        focus_ = {row, col};
        EnsureCellVisible(row, col);
        statusMessage_.clear();
    } else {
        active_ = {row, col};
        anchor_ = {row, col};
        focus_ = {row, col};
        EnsureCellVisible(row, col);
        UpdateMismatchStatusForActive();
    }

    InvalidateRect(hwnd_, nullptr, FALSE);
    NotifyStateChanged();
}

bool SpreadsheetGrid::SelectByReference(const std::wstring& refText) {
    int r = 0, c = 0;
    if (!SpreadsheetModel::ParseCellRef(refText, r, c)) {
        return false;
    }
    if (r < 0 || r >= model_.RowCount() || c < 0 || c >= model_.ColCount()) {
        return false;
    }
    SelectCell(r, c, false);
    SetFocus(hwnd_);
    return true;
}

void SpreadsheetGrid::RunCalculations() {
    if (isEditing_) {
        CommitInlineEdit(0, 0);
    }

    CalculationSummary summary = model_.CalculateAndCheck();
    if (!summary.autoFilledChanges.empty()) {
        std::vector<DoubleSnapshot> snaps;
        snaps.reserve(summary.autoFilledChanges.size());
        for (const auto& ch : summary.autoFilledChanges) {
            snaps.push_back({ch.areaIndex, ch.row, ch.beforeHasValue, ch.beforeValue, ch.afterHasValue, ch.afterValue});
        }
        RecordUndo(std::move(snaps));
    }

    if (summary.mismatchCount > 0) {
        statusMessage_ = L"Calcular: " + std::to_wstring(summary.filledCount) + L" preenchido(s), " +
                         std::to_wstring(summary.mismatchCount) + L" divergência(s) em amarelo.";
    } else if (summary.filledCount > 0) {
        statusMessage_ = L"Calcular: " + std::to_wstring(summary.filledCount) +
                         L" campo(s) preenchido(s) automaticamente. Nenhuma divergência.";
    } else {
        statusMessage_ = L"Calcular: todos os dados preenchidos estão consistentes.";
    }

    InvalidateRect(hwnd_, nullptr, FALSE);
    NotifyStateChanged();
}

void SpreadsheetGrid::UpdateMismatchAtRow(int row) {
    if (isEditing_) {
        CommitInlineEdit(0, 0);
    }
    CalculationChange ch;
    int areaIdx = model_.ActiveAreaIndex();
    if (!model_.ApplySingleMismatch(areaIdx, row, ch)) {
        return;
    }

    RecordUndo({{ch.areaIndex, ch.row, ch.beforeHasValue, ch.beforeValue, ch.afterHasValue, ch.afterValue}});
    statusMessage_ = L"Campo atualizado para " + SpreadsheetModel::FormatDouble(ch.afterValue) + L".";
    InvalidateRect(hwnd_, nullptr, FALSE);
    NotifyStateChanged();
}

void SpreadsheetGrid::UpdateSelectedMismatch() {
    if (!HasSelectedMismatch()) return;
    UpdateMismatchAtRow(active_.row);
}

void SpreadsheetGrid::UpdateAllMismatches() {
    if (isEditing_) {
        CommitInlineEdit(0, 0);
    }
    std::vector<CalculationChange> changes = model_.ApplyAllMismatches();
    if (changes.empty()) return;

    std::vector<DoubleSnapshot> snaps;
    snaps.reserve(changes.size());
    for (const auto& ch : changes) {
        snaps.push_back({ch.areaIndex, ch.row, ch.beforeHasValue, ch.beforeValue, ch.afterHasValue, ch.afterValue});
    }
    RecordUndo(std::move(snaps));

    statusMessage_ = std::to_wstring(changes.size()) + L" campo(s) divergente(s) atualizado(s).";
    InvalidateRect(hwnd_, nullptr, FALSE);
    NotifyStateChanged();
}

void SpreadsheetGrid::BeginInlineEdit(const std::wstring& initialText, bool selectAllText) {
    if (isEditing_ || !IsActiveCellEditable()) return;

    EnsureCellVisible(active_.row, active_.col);
    RECT rc = GetCellRect(active_.row, active_.col);
    rc.left = std::max<LONG>(rc.left + 1, rowHeaderWidth_);
    rc.top = std::max<LONG>(rc.top + 1, colHeaderHeight_);
    rc.right = std::max<LONG>(rc.left + 20, rc.right - 1);
    rc.bottom = std::max<LONG>(rc.top + 16, rc.bottom - 1);

    editOriginalValue_ = model_.GetRaw(active_.row, active_.col);
    isEditing_ = true;
    statusMessage_.clear();

    inlineEdit_ = CreateWindowExW(
        0,
        L"EDIT",
        initialText.c_str(),
        WS_CHILD | WS_VISIBLE | ES_AUTOHSCROLL | ES_RIGHT,
        rc.left + 4, rc.top + 3, (rc.right - rc.left) - 10, (rc.bottom - rc.top) - 4,
        hwnd_,
        reinterpret_cast<HMENU>(static_cast<INT_PTR>(kInlineEditId)),
        hInstance_,
        nullptr);

    if (inlineEdit_) {
        SendMessageW(inlineEdit_, WM_SETFONT, reinterpret_cast<WPARAM>(fontRegular_), TRUE);
        SetWindowSubclass(inlineEdit_, InlineEditSubclassProc, 1, reinterpret_cast<DWORD_PTR>(this));
        SetFocus(inlineEdit_);
        if (selectAllText) {
            SendMessageW(inlineEdit_, EM_SETSEL, 0, -1);
        } else {
            int len = static_cast<int>(initialText.size());
            SendMessageW(inlineEdit_, EM_SETSEL, len, len);
        }
    }
    NotifyStateChanged();
}

bool SpreadsheetGrid::TryApplyDoubleInput(int row, int col, const std::wstring& text, DoubleSnapshot& outSnap) {
    int areaIdx = model_.ActiveAreaIndex();
    double prevVal = 0.0;
    bool prevHas = model_.GetStoredDouble(areaIdx, row, prevVal);

    std::wstring err;
    if (!model_.TrySetValue(row, col, text, err)) {
        statusMessage_ = err;
        MessageBeep(MB_ICONWARNING);
        return false;
    }

    double newVal = 0.0;
    bool newHas = model_.GetStoredDouble(areaIdx, row, newVal);

    outSnap = {areaIdx, row, prevHas, prevVal, newHas, newVal};
    statusMessage_.clear();
    return true;
}

void SpreadsheetGrid::RecordUndo(std::vector<DoubleSnapshot> changes) {
    if (changes.empty()) return;
    undoStack_.push_back({std::move(changes)});
    redoStack_.clear();
}

void SpreadsheetGrid::CommitInlineEdit(int moveRowDelta, int moveColDelta) {
    if (!isEditing_) return;
    isEditing_ = false;

    std::wstring newText;
    if (inlineEdit_) {
        int len = GetWindowTextLengthW(inlineEdit_);
        newText.resize(len);
        if (len > 0) {
            GetWindowTextW(inlineEdit_, &newText[0], len + 1);
        }
        DestroyWindow(inlineEdit_);
        inlineEdit_ = nullptr;
    }

    DoubleSnapshot snap;
    bool ok = true;
    if (newText != editOriginalValue_) {
        ok = TryApplyDoubleInput(active_.row, active_.col, newText, snap);
        if (ok && (snap.beforeHasValue != snap.afterHasValue || snap.beforeValue != snap.afterValue)) {
            RecordUndo({snap});
        }
    }

    SetFocus(hwnd_);
    if (ok && (moveRowDelta != 0 || moveColDelta != 0)) {
        SelectCell(active_.row + moveRowDelta, active_.col + moveColDelta, false);
    } else {
        InvalidateRect(hwnd_, nullptr, FALSE);
        NotifyStateChanged();
    }
}

void SpreadsheetGrid::CancelInlineEdit() {
    if (!isEditing_) return;
    isEditing_ = false;
    if (inlineEdit_) {
        DestroyWindow(inlineEdit_);
        inlineEdit_ = nullptr;
    }
    UpdateMismatchStatusForActive();
    SetFocus(hwnd_);
    InvalidateRect(hwnd_, nullptr, FALSE);
    NotifyStateChanged();
}

void SpreadsheetGrid::Undo() {
    if (undoStack_.empty()) return;
    UndoEntry entry = std::move(undoStack_.back());
    undoStack_.pop_back();

    int targetArea = entry.changes.front().areaIndex;
    for (const auto& ch : entry.changes) {
        model_.SetStoredDouble(ch.areaIndex, ch.row, ch.beforeHasValue, ch.beforeValue);
    }
    redoStack_.push_back(std::move(entry));

    if (targetArea != model_.ActiveAreaIndex()) {
        model_.SetActiveArea(targetArea);
        active_ = {0, SpreadsheetModel::kColValue};
        anchor_ = active_;
        focus_ = active_;
    }
    statusMessage_.clear();
    InvalidateRect(hwnd_, nullptr, FALSE);
    NotifyStateChanged();
}

void SpreadsheetGrid::Redo() {
    if (redoStack_.empty()) return;
    UndoEntry entry = std::move(redoStack_.back());
    redoStack_.pop_back();

    int targetArea = entry.changes.front().areaIndex;
    for (const auto& ch : entry.changes) {
        model_.SetStoredDouble(ch.areaIndex, ch.row, ch.afterHasValue, ch.afterValue);
    }
    undoStack_.push_back(std::move(entry));

    if (targetArea != model_.ActiveAreaIndex()) {
        model_.SetActiveArea(targetArea);
        active_ = {0, SpreadsheetModel::kColValue};
        anchor_ = active_;
        focus_ = active_;
    }
    statusMessage_.clear();
    InvalidateRect(hwnd_, nullptr, FALSE);
    NotifyStateChanged();
}

void SpreadsheetGrid::ClearActiveArea() {
    if (isEditing_) CancelInlineEdit();
    int areaIdx = model_.ActiveAreaIndex();
    std::vector<DoubleSnapshot> changes;
    for (int r = 0; r < model_.RowCount(); ++r) {
        double prev = 0.0;
        if (model_.GetStoredDouble(areaIdx, r, prev)) {
            changes.push_back({areaIdx, r, true, prev, false, 0.0});
        }
    }
    model_.ClearActiveAreaValues();
    RecordUndo(std::move(changes));
    statusMessage_.clear();
    InvalidateRect(hwnd_, nullptr, FALSE);
    NotifyStateChanged();
}

void SpreadsheetGrid::ClearAll() {
    if (isEditing_) CancelInlineEdit();
    model_.ClearAllValues();
    undoStack_.clear();
    redoStack_.clear();
    statusMessage_.clear();
    active_ = {0, SpreadsheetModel::kColValue};
    anchor_ = active_;
    focus_ = active_;
    scrollX_ = 0;
    scrollY_ = 0;
    UpdateScrollBars();
    InvalidateRect(hwnd_, nullptr, FALSE);
    NotifyStateChanged();
}

void SpreadsheetGrid::ClearSelection() {
    CellRange sel = SelectionRange();
    if (sel.endCol < SpreadsheetModel::kColValue) {
        statusMessage_ = L"Coluna A é fixa e não pode ser apagada.";
        MessageBeep(MB_OK);
        NotifyStateChanged();
        return;
    }

    int areaIdx = model_.ActiveAreaIndex();
    std::vector<DoubleSnapshot> changes;
    for (int r = sel.startRow; r <= sel.endRow; ++r) {
        double prev = 0.0;
        if (model_.GetStoredDouble(areaIdx, r, prev)) {
            model_.SetStoredDouble(areaIdx, r, false, 0.0);
            changes.push_back({areaIdx, r, true, prev, false, 0.0});
        }
    }
    RecordUndo(std::move(changes));
    statusMessage_.clear();
    InvalidateRect(hwnd_, nullptr, FALSE);
    NotifyStateChanged();
}

void SpreadsheetGrid::CopySelection() {
    std::wstring tsv = model_.ExportTSV(SelectionRange());
    if (!OpenClipboard(hwnd_)) return;
    EmptyClipboard();

    size_t bytes = (tsv.size() + 1) * sizeof(wchar_t);
    HGLOBAL hMem = GlobalAlloc(GMEM_MOVEABLE, bytes);
    if (hMem) {
        void* ptr = GlobalLock(hMem);
        if (ptr) {
            memcpy(ptr, tsv.c_str(), bytes);
            GlobalUnlock(hMem);
            SetClipboardData(CF_UNICODETEXT, hMem);
        } else {
            GlobalFree(hMem);
        }
    }
    CloseClipboard();
}

void SpreadsheetGrid::CutSelection() {
    CopySelection();
    ClearSelection();
}

void SpreadsheetGrid::PasteClipboard() {
    if (!OpenClipboard(hwnd_)) return;
    HANDLE hData = GetClipboardData(CF_UNICODETEXT);
    std::wstring text;
    if (hData) {
        const wchar_t* ptr = static_cast<const wchar_t*>(GlobalLock(hData));
        if (ptr) {
            text = ptr;
            GlobalUnlock(hData);
        }
    }
    CloseClipboard();

    if (text.empty()) return;

    std::vector<DoubleSnapshot> changes;
    int r = active_.row;
    int c = active_.col;
    int maxR = r;
    int invalidCount = 0;

    std::wstring cell;
    for (size_t i = 0; i <= text.size(); ++i) {
        wchar_t ch = (i < text.size()) ? text[i] : L'\n';
        if (ch == L'\r') continue;

        if (ch == L'\t' || ch == L'\n') {
            if (r >= 0 && r < model_.RowCount() && c == SpreadsheetModel::kColValue) {
                DoubleSnapshot snap;
                if (TryApplyDoubleInput(r, c, cell, snap)) {
                    if (snap.beforeHasValue != snap.afterHasValue || snap.beforeValue != snap.afterValue) {
                        changes.push_back(snap);
                    }
                    maxR = std::max(maxR, r);
                } else {
                    ++invalidCount;
                }
            }
            cell.clear();
            if (ch == L'\t') {
                ++c;
            } else {
                ++r;
                c = active_.col;
            }
        } else {
            cell.push_back(ch);
        }
    }

    RecordUndo(std::move(changes));
    if (invalidCount > 0) {
        statusMessage_ = L"Alguns valores não eram números reais (double) válidos e foram ignorados.";
        MessageBeep(MB_ICONWARNING);
    } else {
        statusMessage_.clear();
    }

    anchor_ = {active_.row, SpreadsheetModel::kColValue};
    focus_ = {std::min(maxR, model_.RowCount() - 1), SpreadsheetModel::kColValue};
    InvalidateRect(hwnd_, nullptr, FALSE);
    NotifyStateChanged();
}

bool SpreadsheetGrid::LoadCSV(const std::wstring& path) {
    if (isEditing_) CancelInlineEdit();
    if (!model_.LoadCSV(path)) return false;
    undoStack_.clear();
    redoStack_.clear();
    statusMessage_.clear();
    SelectCell(0, SpreadsheetModel::kColValue, false);
    UpdateScrollBars();
    return true;
}

bool SpreadsheetGrid::SaveCSV(const std::wstring& path) const {
    return model_.SaveCSV(path);
}

void SpreadsheetGrid::PopulateSampleData() {
    if (isEditing_) CancelInlineEdit();
    model_.PopulateSampleValues();
    undoStack_.clear();
    redoStack_.clear();
    statusMessage_ = L"Dados de exemplo carregados. Clique em 'Calcular' para preencher e validar.";
    SelectCell(0, SpreadsheetModel::kColValue, false);
    UpdateScrollBars();
    InvalidateRect(hwnd_, nullptr, FALSE);
    NotifyStateChanged();
}

void SpreadsheetGrid::NotifyStateChanged() {
    if (onStateChanged_) {
        onStateChanged_();
    }
}
