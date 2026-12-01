#include "WingDesignPanel.h"

#include <algorithm>
#include <cmath>
#include <iomanip>
#include <sstream>
#include <string>
#include <utility>
#include <vector>

namespace {

constexpr wchar_t kWingPanelClass[] = L"AeroWingDesignPanelClass";
constexpr double kPi = 3.14159265358979323846;

constexpr COLORREF kPanelBg = RGB(246, 247, 249);
constexpr COLORREF kCanvasBg = RGB(250, 252, 255);
constexpr COLORREF kCanvasGrid = RGB(230, 237, 244);
constexpr COLORREF kBorderGray = RGB(208, 215, 222);
constexpr COLORREF kExcelGreen = RGB(33, 115, 70);
constexpr COLORREF kWingFill = RGB(224, 240, 252);
constexpr COLORREF kWingOutline = RGB(28, 86, 132);
constexpr COLORREF kWingRib = RGB(176, 206, 230);
constexpr COLORREF kQuarterChordColor = RGB(0, 120, 212);
constexpr COLORREF kMacColor = RGB(214, 78, 24);
constexpr COLORREF kDimColor = RGB(90, 98, 108);
constexpr COLORREF kTextPrimary = RGB(30, 34, 40);
constexpr COLORREF kTextMuted = RGB(100, 108, 118);

std::wstring Fmt(double val, int decimals = 3, const std::wstring& suffix = L"") {
    if (std::abs(val) < 1e-12) val = 0.0;
    std::wostringstream oss;
    oss << std::fixed << std::setprecision(decimals) << val;
    std::wstring s = oss.str();
    // Trim trailing zeros after decimal point if decimals > 2
    if (decimals > 2 && s.find(L'.') != std::wstring::npos) {
        while (!s.empty() && s.back() == L'0') s.pop_back();
        if (!s.empty() && s.back() == L'.') s.pop_back();
    }
    if (!suffix.empty()) {
        s += L" " + suffix;
    }
    return s;
}

} // namespace

WingDesignPanel::WingDesignPanel() = default;

WingDesignPanel::~WingDesignPanel() {
    if (fontRegular_) DeleteObject(fontRegular_);
    if (fontBold_) DeleteObject(fontBold_);
    if (fontSmall_) DeleteObject(fontSmall_);
}

ATOM WingDesignPanel::RegisterPanelClass(HINSTANCE hInstance) {
    WNDCLASSEXW wc = {};
    wc.cbSize = sizeof(wc);
    wc.style = CS_HREDRAW | CS_VREDRAW;
    wc.lpfnWndProc = WingDesignPanel::WndProc;
    wc.hInstance = hInstance;
    wc.hCursor = LoadCursor(nullptr, IDC_ARROW);
    wc.hbrBackground = nullptr;
    wc.lpszClassName = kWingPanelClass;
    return RegisterClassExW(&wc);
}

bool WingDesignPanel::Create(HWND parent, HINSTANCE hInstance, int x, int y, int width, int height) {
    RegisterPanelClass(hInstance);
    hwnd_ = CreateWindowExW(
        0,
        kWingPanelClass,
        L"",
        WS_CHILD | WS_VISIBLE | WS_CLIPCHILDREN,
        x, y, width, height,
        parent,
        nullptr,
        hInstance,
        this);
    return hwnd_ != nullptr;
}

void WingDesignPanel::SetWingData(const WingGeometryResult& data) {
    wing_ = data;
    if (hwnd_) {
        InvalidateRect(hwnd_, nullptr, FALSE);
    }
}

LRESULT CALLBACK WingDesignPanel::WndProc(HWND hwnd, UINT msg, WPARAM wParam, LPARAM lParam) {
    WingDesignPanel* self = nullptr;
    if (msg == WM_NCCREATE) {
        auto* cs = reinterpret_cast<CREATESTRUCTW*>(lParam);
        self = static_cast<WingDesignPanel*>(cs->lpCreateParams);
        SetWindowLongPtrW(hwnd, GWLP_USERDATA, reinterpret_cast<LONG_PTR>(self));
        self->hwnd_ = hwnd;
    } else {
        self = reinterpret_cast<WingDesignPanel*>(GetWindowLongPtrW(hwnd, GWLP_USERDATA));
    }
    if (self) {
        return self->HandleMessage(msg, wParam, lParam);
    }
    return DefWindowProcW(hwnd, msg, wParam, lParam);
}

LRESULT WingDesignPanel::HandleMessage(UINT msg, WPARAM wParam, LPARAM lParam) {
    switch (msg) {
    case WM_CREATE:
        OnCreate();
        return 0;
    case WM_ERASEBKGND:
        return 1;
    case WM_PAINT:
        OnPaint();
        return 0;
    default:
        break;
    }
    return DefWindowProcW(hwnd_, msg, wParam, lParam);
}

void WingDesignPanel::OnCreate() {
    fontRegular_ = CreateFontW(
        -14, 0, 0, 0, FW_NORMAL, FALSE, FALSE, FALSE,
        DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS, CLEARTYPE_QUALITY,
        DEFAULT_PITCH | FF_DONTCARE, L"Segoe UI");

    fontBold_ = CreateFontW(
        -14, 0, 0, 0, FW_SEMIBOLD, FALSE, FALSE, FALSE,
        DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS, CLEARTYPE_QUALITY,
        DEFAULT_PITCH | FF_DONTCARE, L"Segoe UI");

    fontSmall_ = CreateFontW(
        -12, 0, 0, 0, FW_NORMAL, FALSE, FALSE, FALSE,
        DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS, CLEARTYPE_QUALITY,
        DEFAULT_PITCH | FF_DONTCARE, L"Segoe UI");
}

void WingDesignPanel::OnPaint() {
    PAINTSTRUCT ps;
    HDC hdc = BeginPaint(hwnd_, &ps);

    RECT rc;
    GetClientRect(hwnd_, &rc);
    int w = rc.right - rc.left;
    int h = rc.bottom - rc.top;
    if (w > 0 && h > 0) {
        HDC memDC = CreateCompatibleDC(hdc);
        HBITMAP bmp = CreateCompatibleBitmap(hdc, w, h);
        HGDIOBJ oldBmp = SelectObject(memDC, bmp);

        PaintPanel(memDC, rc);
        BitBlt(hdc, 0, 0, w, h, memDC, 0, 0, SRCCOPY);

        SelectObject(memDC, oldBmp);
        DeleteObject(bmp);
        DeleteDC(memDC);
    }

    EndPaint(hwnd_, &ps);
}

void WingDesignPanel::PaintPanel(HDC hdc, const RECT& clientRect) {
    HBRUSH bgBrush = CreateSolidBrush(kPanelBg);
    HBRUSH hdrBrush = CreateSolidBrush(RGB(243, 243, 243));
    HPEN borderPen = CreatePen(PS_SOLID, 1, kBorderGray);

    FillRect(hdc, &clientRect, bgBrush);
    SetBkMode(hdc, TRANSPARENT);

    // Header bar matching grid header height (28px)
    constexpr int kHeaderH = 28;
    RECT hdrRect{0, 0, clientRect.right, kHeaderH};
    FillRect(hdc, &hdrRect, hdrBrush);

    HPEN oldPen = static_cast<HPEN>(SelectObject(hdc, borderPen));
    MoveToEx(hdc, 0, kHeaderH - 1, nullptr);
    LineTo(hdc, clientRect.right, kHeaderH - 1);
    MoveToEx(hdc, 0, 0, nullptr);
    LineTo(hdc, 0, clientRect.bottom);

    HGDIOBJ oldFont = SelectObject(hdc, fontBold_);
    SetTextColor(hdc, kExcelGreen);
    RECT titleRc{12, 0, clientRect.right - 12, kHeaderH};
    DrawTextW(hdc, L"Design de Asa — Esboço 2D & Cálculos Automáticos", -1, &titleRc,
              DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);

    int bodyTop = kHeaderH + 10;
    int margin = 12;
    int availH = std::max(120, static_cast<int>(clientRect.bottom) - bodyTop - margin);
    int metricsH = std::clamp(availH * 38 / 100, 175, 245);
    int canvasH = std::max(100, availH - metricsH - 10);

    RECT canvasRect{margin, bodyTop, clientRect.right - margin, bodyTop + canvasH};
    RECT metricsRect{margin, canvasRect.bottom + 10, clientRect.right - margin, clientRect.bottom - margin};

    PaintCanvas2D(hdc, canvasRect);
    PaintCalculatedMetrics(hdc, metricsRect);

    SelectObject(hdc, oldFont);
    SelectObject(hdc, oldPen);
    DeleteObject(bgBrush);
    DeleteObject(hdrBrush);
    DeleteObject(borderPen);
}

void WingDesignPanel::PaintCanvas2D(HDC hdc, const RECT& canvasRect) {
    if (canvasRect.right <= canvasRect.left || canvasRect.bottom <= canvasRect.top) return;

    HBRUSH canvasBrush = CreateSolidBrush(kCanvasBg);
    HPEN gridPen = CreatePen(PS_SOLID, 1, kCanvasGrid);
    HPEN borderPen = CreatePen(PS_SOLID, 1, kBorderGray);

    FillRect(hdc, &canvasRect, canvasBrush);

    HRGN clip = CreateRectRgnIndirect(&canvasRect);
    SelectClipRgn(hdc, clip);

    // CAD background grid (24px spacing)
    HPEN oldPen = static_cast<HPEN>(SelectObject(hdc, gridPen));
    for (int gx = canvasRect.left + 24; gx < canvasRect.right; gx += 24) {
        MoveToEx(hdc, gx, canvasRect.top, nullptr);
        LineTo(hdc, gx, canvasRect.bottom);
    }
    for (int gy = canvasRect.top + 24; gy < canvasRect.bottom; gy += 24) {
        MoveToEx(hdc, canvasRect.left, gy, nullptr);
        LineTo(hdc, canvasRect.right, gy);
    }

    if (!wing_.valid) {
        SelectObject(hdc, fontRegular_);
        SetTextColor(hdc, kTextMuted);
        RECT msgRc = canvasRect;
        DrawTextW(hdc,
                  L"Informe Envergadura, Corda da Raiz e Corda da Ponta (> 0)\nna aba 'Asa' para gerar o esboço 2D.",
                  -1, &msgRc, DT_CENTER | DT_VCENTER | DT_WORDBREAK);
    } else {
        int totalH = canvasRect.bottom - canvasRect.top;
        int planH = (totalH * 68) / 100;
        RECT planRect{canvasRect.left, canvasRect.top, canvasRect.right, canvasRect.top + planH};
        RECT frontRect{canvasRect.left, planRect.bottom, canvasRect.right, canvasRect.bottom};

        PaintPlanformView(hdc, planRect);

        SelectObject(hdc, borderPen);
        MoveToEx(hdc, canvasRect.left, planRect.bottom, nullptr);
        LineTo(hdc, canvasRect.right, planRect.bottom);

        PaintFrontView(hdc, frontRect);
    }

    SelectClipRgn(hdc, nullptr);
    DeleteObject(clip);

    SelectObject(hdc, borderPen);
    SelectObject(hdc, GetStockObject(NULL_BRUSH));
    Rectangle(hdc, canvasRect.left, canvasRect.top, canvasRect.right, canvasRect.bottom);

    SelectObject(hdc, oldPen);
    DeleteObject(canvasBrush);
    DeleteObject(gridPen);
    DeleteObject(borderPen);
}

void WingDesignPanel::PaintPlanformView(HDC hdc, const RECT& rect) {
    int w = rect.right - rect.left;
    int h = rect.bottom - rect.top;
    if (w < 80 || h < 60) return;

    double halfSpan = wing_.wingspan * 0.5;
    double sweepRad = std::clamp(wing_.sweepLE_deg, -65.0, 65.0) * kPi / 180.0;
    double xTipLE = halfSpan * std::tan(sweepRad);
    double xTipTE = xTipLE + wing_.tipChord;

    double minLon = std::min({0.0, xTipLE});
    double maxLon = std::max({wing_.rootChord, xTipTE});
    double lonSpan = std::max(0.05, maxLon - minLon);

    int padX = 54;
    int padTop = 44;
    int padBottom = 26;
    double scaleX = static_cast<double>(std::max(20, w - 2 * padX)) / wing_.wingspan;
    double scaleY = static_cast<double>(std::max(20, h - padTop - padBottom)) / lonSpan;
    double scale = std::min(scaleX, scaleY);

    double drawW = wing_.wingspan * scale;
    double drawH = lonSpan * scale;

    int cx = rect.left + w / 2;
    int topY = rect.top + padTop + static_cast<int>((h - padTop - padBottom - drawH) * 0.5);

    auto toScreen = [&](double yMeters, double xMeters) -> POINT {
        int sx = cx + static_cast<int>(std::round(yMeters * scale));
        int sy = topY + static_cast<int>(std::round((xMeters - minLon) * scale));
        return {sx, sy};
    };

    // Wing polygons (Left & Right panels)
    POINT rightWing[4] = {
        toScreen(0.0, 0.0),
        toScreen(halfSpan, xTipLE),
        toScreen(halfSpan, xTipTE),
        toScreen(0.0, wing_.rootChord)
    };
    POINT leftWing[4] = {
        toScreen(0.0, 0.0),
        toScreen(-halfSpan, xTipLE),
        toScreen(-halfSpan, xTipTE),
        toScreen(0.0, wing_.rootChord)
    };

    HBRUSH wingBrush = CreateSolidBrush(kWingFill);
    HPEN outlinePen = CreatePen(PS_SOLID, 2, kWingOutline);
    HPEN ribPen = CreatePen(PS_SOLID, 1, kWingRib);
    HPEN axisPen = CreatePen(PS_DASHDOT, 1, RGB(150, 160, 170));
    HPEN c4Pen = CreatePen(PS_DASH, 1, kQuarterChordColor);
    HPEN macPen = CreatePen(PS_SOLID, 3, kMacColor);
    HPEN dimPen = CreatePen(PS_SOLID, 1, kDimColor);

    HGDIOBJ oldBrush = SelectObject(hdc, wingBrush);
    HPEN oldPen = static_cast<HPEN>(SelectObject(hdc, outlinePen));

    Polygon(hdc, leftWing, 4);
    Polygon(hdc, rightWing, 4);

    // Subtle CAD ribs along both semi-wings
    SelectObject(hdc, ribPen);
    constexpr int kRibCount = 5;
    for (int i = 1; i < kRibCount; ++i) {
        double t = static_cast<double>(i) / kRibCount;
        double y = t * halfSpan;
        double xLE = t * xTipLE;
        double c = wing_.rootChord + t * (wing_.tipChord - wing_.rootChord);

        POINT pTopR = toScreen(y, xLE);
        POINT pBotR = toScreen(y, xLE + c);
        MoveToEx(hdc, pTopR.x, pTopR.y, nullptr);
        LineTo(hdc, pBotR.x, pBotR.y);

        POINT pTopL = toScreen(-y, xLE);
        POINT pBotL = toScreen(-y, xLE + c);
        MoveToEx(hdc, pTopL.x, pTopL.y, nullptr);
        LineTo(hdc, pBotL.x, pBotL.y);
    }

    // Re-stroke wing outline crisp on top of ribs
    SelectObject(hdc, outlinePen);
    SelectObject(hdc, GetStockObject(NULL_BRUSH));
    Polygon(hdc, leftWing, 4);
    Polygon(hdc, rightWing, 4);

    // Center symmetry axis
    SelectObject(hdc, axisPen);
    MoveToEx(hdc, cx, rect.top + 24, nullptr);
    LineTo(hdc, cx, rect.bottom - 8);

    // Quarter-chord line (c/4)
    SelectObject(hdc, c4Pen);
    POINT c4Root = toScreen(0.0, 0.25 * wing_.rootChord);
    POINT c4Right = toScreen(halfSpan, xTipLE + 0.25 * wing_.tipChord);
    POINT c4Left = toScreen(-halfSpan, xTipLE + 0.25 * wing_.tipChord);
    MoveToEx(hdc, c4Left.x, c4Left.y, nullptr);
    LineTo(hdc, c4Root.x, c4Root.y);
    LineTo(hdc, c4Right.x, c4Right.y);

    // Mean Aerodynamic Chord (CMA) bar on right semi-wing
    SelectObject(hdc, macPen);
    POINT macTop = toScreen(wing_.macY, wing_.macX);
    POINT macBot = toScreen(wing_.macY, wing_.macX + wing_.mac);
    MoveToEx(hdc, macTop.x, macTop.y, nullptr);
    LineTo(hdc, macBot.x, macBot.y);

    // Dimension lines: Wingspan (b) above wing
    SelectObject(hdc, dimPen);
    int dimY = std::max<int>(rect.top + 26, topY - 14);
    int leftX = cx - static_cast<int>(std::round(drawW * 0.5));
    int rightX = cx + static_cast<int>(std::round(drawW * 0.5));

    MoveToEx(hdc, leftX, dimY, nullptr);
    LineTo(hdc, rightX, dimY);
    MoveToEx(hdc, leftX, dimY - 4, nullptr);
    LineTo(hdc, leftX, dimY + 4);
    MoveToEx(hdc, rightX, dimY - 4, nullptr);
    LineTo(hdc, rightX, dimY + 4);

    HGDIOBJ oldFont = SelectObject(hdc, fontSmall_);
    SetTextColor(hdc, kDimColor);
    std::wstring spanLabel = L"b = " + Fmt(wing_.wingspan, 3, L"m");
    RECT spanRc{leftX, dimY - 16, rightX, dimY};
    DrawTextW(hdc, spanLabel.c_str(), -1, &spanRc, DT_CENTER | DT_BOTTOM | DT_SINGLELINE | DT_NOPREFIX);

    // Tip chord dimension on right tip
    POINT tipTop = toScreen(halfSpan, xTipLE);
    POINT tipBot = toScreen(halfSpan, xTipTE);
    int tipDimX = tipTop.x + 10;
    MoveToEx(hdc, tipDimX, tipTop.y, nullptr);
    LineTo(hdc, tipDimX, tipBot.y);
    MoveToEx(hdc, tipDimX - 3, tipTop.y, nullptr);
    LineTo(hdc, tipDimX + 3, tipTop.y);
    MoveToEx(hdc, tipDimX - 3, tipBot.y, nullptr);
    LineTo(hdc, tipDimX + 3, tipBot.y);

    std::wstring ctLabel = L"ct=" + Fmt(wing_.tipChord, 2, L"m");
    RECT ctRc{tipDimX + 4, (tipTop.y + tipBot.y) / 2 - 8, rect.right - 4, (tipTop.y + tipBot.y) / 2 + 8};
    DrawTextW(hdc, ctLabel.c_str(), -1, &ctRc, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);

    // CMA label
    SetTextColor(hdc, kMacColor);
    RECT macRc{macTop.x + 5, macBot.y - 14, rect.right - 4, macBot.y + 4};
    std::wstring macLabel = L"CMA=" + Fmt(wing_.mac, 3, L"m");
    DrawTextW(hdc, macLabel.c_str(), -1, &macRc, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);

    // Root chord label
    SetTextColor(hdc, kWingOutline);
    POINT rootBot = toScreen(0.0, wing_.rootChord);
    RECT crRc{cx + 5, rootBot.y - 16, cx + 110, rootBot.y + 2};
    std::wstring crLabel = L"cr=" + Fmt(wing_.rootChord, 2, L"m");
    DrawTextW(hdc, crLabel.c_str(), -1, &crRc, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);

    // Top-left View Title & Legend
    SelectObject(hdc, fontBold_);
    SetTextColor(hdc, kTextPrimary);
    RECT lblRc{rect.left + 10, rect.top + 6, rect.left + 200, rect.top + 24};
    DrawTextW(hdc, L"Vista Superior (Planta)", -1, &lblRc, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);

    SelectObject(hdc, fontSmall_);
    SetTextColor(hdc, kQuarterChordColor);
    RECT legRc{rect.right - 165, rect.top + 6, rect.right - 8, rect.top + 24};
    DrawTextW(hdc, L"--- c/4    |    — CMA", -1, &legRc, DT_RIGHT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);

    SelectObject(hdc, oldFont);
    SelectObject(hdc, oldPen);
    SelectObject(hdc, oldBrush);

    DeleteObject(wingBrush);
    DeleteObject(outlinePen);
    DeleteObject(ribPen);
    DeleteObject(axisPen);
    DeleteObject(c4Pen);
    DeleteObject(macPen);
    DeleteObject(dimPen);
}

void WingDesignPanel::PaintFrontView(HDC hdc, const RECT& rect) {
    int w = rect.right - rect.left;
    int h = rect.bottom - rect.top;
    if (w < 80 || h < 45) return;

    double halfProj = wing_.projectedSpan * 0.5;
    double tipZ = wing_.tipHeight;
    double maxVert = std::max(0.15, std::abs(tipZ) * 2.0);

    int padX = 48;
    int padY = 18;
    double scaleX = static_cast<double>(std::max(20, w - 2 * padX)) / std::max(0.1, wing_.wingspan);
    double scaleY = static_cast<double>(std::max(16, h - 2 * padY)) / maxVert;
    double scale = std::min(scaleX, scaleY);

    int cx = rect.left + w / 2;
    int baseY = rect.top + (h / 2) + (tipZ >= 0 ? 10 : -6);

    int rx = cx + static_cast<int>(std::round(halfProj * scale));
    int lx = cx - static_cast<int>(std::round(halfProj * scale));
    int ty = baseY - static_cast<int>(std::round(tipZ * scale));

    HPEN refPen = CreatePen(PS_DOT, 1, RGB(165, 175, 185));
    HPEN wingPen = CreatePen(PS_SOLID, 3, kWingOutline);
    HBRUSH nodeBrush = CreateSolidBrush(kWingOutline);

    HPEN oldPen = static_cast<HPEN>(SelectObject(hdc, refPen));
    MoveToEx(hdc, lx - 10, baseY, nullptr);
    LineTo(hdc, rx + 10, baseY);

    SelectObject(hdc, wingPen);
    MoveToEx(hdc, lx, ty, nullptr);
    LineTo(hdc, cx, baseY);
    LineTo(hdc, rx, ty);

    HGDIOBJ oldBrush = SelectObject(hdc, nodeBrush);
    Ellipse(hdc, cx - 3, baseY - 3, cx + 4, baseY + 4);

    HGDIOBJ oldFont = SelectObject(hdc, fontBold_);
    SetTextColor(hdc, kTextPrimary);
    RECT titleRc{rect.left + 10, rect.top + 5, rect.left + 210, rect.top + 22};
    DrawTextW(hdc, L"Vista Frontal (Diedro)", -1, &titleRc, DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);

    SelectObject(hdc, fontSmall_);
    SetTextColor(hdc, kDimColor);
    std::wstring info = L"Γ = " + Fmt(wing_.dihedral_deg, 1, L"°") +
                        L"   |   Δz ponta = " + Fmt(wing_.tipHeight, 3, L"m");
    RECT infoRc{rect.right - 230, rect.top + 5, rect.right - 10, rect.top + 22};
    DrawTextW(hdc, info.c_str(), -1, &infoRc, DT_RIGHT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);

    SelectObject(hdc, oldFont);
    SelectObject(hdc, oldBrush);
    SelectObject(hdc, oldPen);
    DeleteObject(refPen);
    DeleteObject(wingPen);
    DeleteObject(nodeBrush);
}

void WingDesignPanel::PaintCalculatedMetrics(HDC hdc, const RECT& rect) {
    if (rect.right <= rect.left || rect.bottom <= rect.top) return;

    HBRUSH cardBrush = CreateSolidBrush(RGB(255, 255, 255));
    HBRUSH hdrBrush = CreateSolidBrush(RGB(240, 245, 242));
    HPEN borderPen = CreatePen(PS_SOLID, 1, kBorderGray);
    HPEN rowPen = CreatePen(PS_SOLID, 1, RGB(236, 239, 242));

    FillRect(hdc, &rect, cardBrush);

    constexpr int kCardHdrH = 26;
    RECT hdrRc{rect.left, rect.top, rect.right, rect.top + kCardHdrH};
    FillRect(hdc, &hdrRc, hdrBrush);

    HPEN oldPen = static_cast<HPEN>(SelectObject(hdc, borderPen));
    MoveToEx(hdc, rect.left, hdrRc.bottom, nullptr);
    LineTo(hdc, rect.right, hdrRc.bottom);

    HGDIOBJ oldFont = SelectObject(hdc, fontBold_);
    SetTextColor(hdc, kExcelGreen);
    RECT hdrTextRc{rect.left + 10, rect.top, rect.right - 10, hdrRc.bottom};
    DrawTextW(hdc, L"Propriedades Calculadas Automaticamente", -1, &hdrTextRc,
              DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_NOPREFIX);

    struct MetricItem {
        std::wstring name;
        std::wstring value;
    };

    std::vector<MetricItem> items;
    if (wing_.valid) {
        items = {
            {L"Área Alar (S)", Fmt(wing_.area, 4, L"m²")},
            {L"Alongamento (AR)", Fmt(wing_.aspectRatio, 3)},
            {L"Afilamento (λ = ct/cr)", Fmt(wing_.taperRatio, 3)},
            {L"Corda Média (CMA)", Fmt(wing_.mac, 4, L"m")},
            {L"Posição Spanwise y_CMA", Fmt(wing_.macY, 4, L"m")},
            {L"Recuo x_CMA", Fmt(wing_.macX, 4, L"m")},
            {L"Enflechamento c/4 (Λc/4)", Fmt(wing_.sweepC4_deg, 2, L"°")},
            {L"Envergadura Projetada", Fmt(wing_.projectedSpan, 3, L"m")},
            {L"Eficiência de Oswald (e)", Fmt(wing_.oswaldE, 3)},
            {L"Fator Induzido (k)", Fmt(wing_.inducedFactorK, 4)},
            {L"Área Molhada (Swet)", Fmt(wing_.wettedArea, 4, L"m²")},
            {L"Carga Alar (W/S)", wing_.hasWingLoading
                                      ? (Fmt(wing_.wingLoadingN, 1, L"N/m²") + L" (" + Fmt(wing_.wingLoadingGdm2, 1, L"g/dm²") + L")")
                                      : L"Informe MTOW em Geral"}
        };
    } else {
        items = {
            {L"Status", L"Aguardando dimensões válidas na aba 'Asa'"}
        };
    }

    int bodyTop = hdrRc.bottom + 4;
    int bodyH = std::max(20, static_cast<int>(rect.bottom - bodyTop - 4));
    int cols = (rect.right - rect.left >= 440 && items.size() > 1) ? 2 : 1;
    int rows = static_cast<int>((items.size() + cols - 1) / cols);
    int rowH = std::max(20, bodyH / std::max(1, rows));
    int colW = (rect.right - rect.left) / cols;

    for (size_t i = 0; i < items.size(); ++i) {
        int col = static_cast<int>(i) % cols;
        int row = static_cast<int>(i) / cols;
        int x0 = rect.left + col * colW;
        int y0 = bodyTop + row * rowH;
        int x1 = (col == cols - 1) ? rect.right : (x0 + colW);
        int y1 = std::min(static_cast<int>(rect.bottom - 2), y0 + rowH);
        if (y0 >= rect.bottom) break;

        SelectObject(hdc, rowPen);
        MoveToEx(hdc, x0 + 6, y1 - 1, nullptr);
        LineTo(hdc, x1 - 6, y1 - 1);
        if (cols == 2 && col == 0) {
            MoveToEx(hdc, x1, y0 + 3, nullptr);
            LineTo(hdc, x1, y1 - 3);
        }

        SelectObject(hdc, fontSmall_);
        SetTextColor(hdc, kTextMuted);
        RECT nameRc{x0 + 10, y0, (x0 + x1) / 2 + 12, y1};
        DrawTextW(hdc, items[i].name.c_str(), -1, &nameRc,
                  DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS | DT_NOPREFIX);

        SelectObject(hdc, fontBold_);
        SetTextColor(hdc, wing_.valid ? kTextPrimary : kTextMuted);
        RECT valRc{(x0 + x1) / 2 + 6, y0, x1 - 10, y1};
        DrawTextW(hdc, items[i].value.c_str(), -1, &valRc,
                  DT_RIGHT | DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS | DT_NOPREFIX);
    }

    SelectObject(hdc, borderPen);
    SelectObject(hdc, GetStockObject(NULL_BRUSH));
    Rectangle(hdc, rect.left, rect.top, rect.right, rect.bottom);

    SelectObject(hdc, oldFont);
    SelectObject(hdc, oldPen);
    DeleteObject(cardBrush);
    DeleteObject(hdrBrush);
    DeleteObject(borderPen);
    DeleteObject(rowPen);
}
