#define WIN32_LEAN_AND_MEAN
#ifndef NOMINMAX
#define NOMINMAX
#endif

#include <windows.h>
#include <objidl.h>
#include <gdiplus.h>
#include <commdlg.h>

#include "LoadsChartsPanel.h"

#include <algorithm>
#include <cmath>
#include <iomanip>
#include <memory>
#include <sstream>
#include <vector>

#pragma comment(lib, "Gdiplus.lib")
#pragma comment(lib, "Comdlg32.lib")

namespace {

constexpr wchar_t kLoadsChartsClass[] = L"AeroLoadsChartsPanelClass";
constexpr int kHeaderHeight = 40;
constexpr int kCardTitleHeight = 32;

constexpr int kIdBtnCalcCharts = 4001;
constexpr int kIdBtnExportBase = 4010; // 4010..4013

constexpr COLORREF kPanelBg = RGB(246, 247, 249);
constexpr COLORREF kHeaderBg = RGB(243, 243, 243);
constexpr COLORREF kBorderColor = RGB(208, 215, 222);
constexpr COLORREF kExcelGreen = RGB(33, 115, 70);

struct ChartSeries {
    std::wstring label;
    Gdiplus::Color color;
    Gdiplus::DashStyle dash = Gdiplus::DashStyleSolid;
    float width = 2.2f;
    std::vector<Point2D> points;
};

struct ChartSpec {
    std::wstring title;
    std::wstring subtitle;
    std::wstring defaultFileName;
    std::wstring xLabel;
    std::wstring yLabel;
    bool drawZeroLineY = false;
    std::vector<ChartSeries> series;
    std::vector<std::pair<double, std::wstring>> xMarkers;
};

std::wstring FmtNum(double val, int decimals = 2) {
    if (std::abs(val) < 1e-12) val = 0.0;
    std::wostringstream oss;
    oss << std::fixed << std::setprecision(decimals) << val;
    std::wstring s = oss.str();
    if (decimals > 1 && s.find(L'.') != std::wstring::npos) {
        while (!s.empty() && s.back() == L'0') s.pop_back();
        if (!s.empty() && s.back() == L'.') s.pop_back();
    }
    return s;
}

ChartSpec BuildChartSpec(const LoadsChartsData& d, int index) {
    ChartSpec spec;
    switch (index) {
    case 0:
        spec.title = L"1. Diagrama V-n (Envelope de Voo)";
        spec.defaultFileName = L"diagrama_vn.png";
        spec.xLabel = L"Velocidade V (m/s)";
        spec.yLabel = L"Fator de Carga n (g)";
        spec.drawZeroLineY = true;
        if (d.valid) {
            spec.subtitle = L"Vs=" + FmtNum(d.vStall, 1) + L" m/s  |  Va=" + FmtNum(d.vManeuver, 1) +
                            L" m/s  |  Vd=" + FmtNum(d.vDive, 1) + L" m/s";
            spec.series.push_back({L"Limite (+)", Gdiplus::Color(28, 86, 132), Gdiplus::DashStyleSolid, 2.4f, d.vnLimitUpper});
            spec.series.push_back({L"Limite (-)", Gdiplus::Color(28, 86, 132), Gdiplus::DashStyleSolid, 2.4f, d.vnLimitLower});
            spec.series.push_back({L"Último (+)", Gdiplus::Color(214, 78, 24), Gdiplus::DashStyleDash, 1.6f, d.vnUltUpper});
            spec.series.push_back({L"Último (-)", Gdiplus::Color(214, 78, 24), Gdiplus::DashStyleDash, 1.6f, d.vnUltLower});
            spec.xMarkers.push_back({d.vStall, L"Vs"});
            spec.xMarkers.push_back({d.vManeuver, L"Va"});
            spec.xMarkers.push_back({d.vCruise, L"Vc"});
            spec.xMarkers.push_back({d.vDive, L"Vd"});
        }
        break;

    case 1:
        spec.title = L"2. Distribuição de Sustentação (Schrenk)";
        spec.defaultFileName = L"distribuicao_sustentacao.png";
        spec.xLabel = L"Posição na Semiasa y (m)";
        spec.yLabel = L"Sustentação L'(y) (N/m)";
        if (d.valid) {
            spec.subtitle = L"Carga Máx.: " + FmtNum(d.maxLiftPerMeter, 1) + L" N/m  |  n = " + FmtNum(d.nPos, 2);
            spec.series.push_back({L"Schrenk", Gdiplus::Color(33, 115, 70), Gdiplus::DashStyleSolid, 2.5f, d.liftSchrenk});
            spec.series.push_back({L"Elíptica (ref.)", Gdiplus::Color(100, 116, 139), Gdiplus::DashStyleDash, 1.6f, d.liftElliptic});
        }
        break;

    case 2:
        spec.title = L"3. Esforço Cortante na Semiasa V(y)";
        spec.defaultFileName = L"esforco_cortante.png";
        spec.xLabel = L"Posição na Semiasa y (m)";
        spec.yLabel = L"Cortante V(y) (N)";
        if (d.valid) {
            spec.subtitle = L"Cortante na Raiz: " + FmtNum(d.rootShearN, 1) + L" N";
            spec.series.push_back({L"V(y) Limite", Gdiplus::Color(0, 120, 212), Gdiplus::DashStyleSolid, 2.5f, d.shearForce});
        }
        break;

    case 3:
    default:
        spec.title = L"4. Momento Fletor na Semiasa M(y)";
        spec.defaultFileName = L"momento_fletor.png";
        spec.xLabel = L"Posição na Semiasa y (m)";
        spec.yLabel = L"Momento M(y) (N·m)";
        if (d.valid) {
            spec.subtitle = L"M_raiz Limite: " + FmtNum(d.rootMomentNm, 1) +
                            L" N·m  |  Último: " + FmtNum(d.ultRootMomentNm, 1) + L" N·m";
            spec.series.push_back({L"M(y) Limite", Gdiplus::Color(185, 28, 28), Gdiplus::DashStyleSolid, 2.4f, d.bendingMomentLimit});
            spec.series.push_back({L"M(y) Último", Gdiplus::Color(217, 119, 6), Gdiplus::DashStyleDash, 1.7f, d.bendingMomentUlt});
        }
        break;
    }
    return spec;
}

void DrawChartToGraphics(Gdiplus::Graphics& g, const Gdiplus::RectF& rect, const LoadsChartsData& data, int index, bool isExport) {
    g.SetSmoothingMode(Gdiplus::SmoothingModeAntiAlias);
    g.SetTextRenderingHint(Gdiplus::TextRenderingHintClearTypeGridFit);

    ChartSpec spec = BuildChartSpec(data, index);

    Gdiplus::SolidBrush whiteBrush(Gdiplus::Color(255, 255, 255));
    g.FillRectangle(&whiteBrush, rect);

    Gdiplus::FontFamily ff(L"Segoe UI");
    Gdiplus::Font titleFont(&ff, isExport ? 16.0f : 10.5f, Gdiplus::FontStyleBold, Gdiplus::UnitPoint);
    Gdiplus::Font subFont(&ff, isExport ? 11.0f : 8.5f, Gdiplus::FontStyleRegular, Gdiplus::UnitPoint);
    Gdiplus::Font axisFont(&ff, isExport ? 10.5f : 8.0f, Gdiplus::FontStyleRegular, Gdiplus::UnitPoint);
    Gdiplus::Font axisTitleFont(&ff, isExport ? 11.5f : 8.5f, Gdiplus::FontStyleBold, Gdiplus::UnitPoint);

    Gdiplus::SolidBrush textDark(Gdiplus::Color(30, 34, 40));
    Gdiplus::SolidBrush textMuted(Gdiplus::Color(95, 105, 118));
    Gdiplus::SolidBrush textGreen(Gdiplus::Color(33, 115, 70));

    float topOffset = 6.0f;
    if (isExport) {
        Gdiplus::SolidBrush hdrBrush(Gdiplus::Color(243, 246, 244));
        Gdiplus::RectF hdrRc(rect.X, rect.Y, rect.Width, 64.0f);
        g.FillRectangle(&hdrBrush, hdrRc);
        Gdiplus::Pen sepPen(Gdiplus::Color(208, 215, 222), 1.0f);
        g.DrawLine(&sepPen, rect.X, rect.Y + 64.0f, rect.X + rect.Width, rect.Y + 64.0f);

        g.DrawString(spec.title.c_str(), -1, &titleFont, Gdiplus::PointF(rect.X + 20.0f, rect.Y + 10.0f), &textGreen);
        g.DrawString(spec.subtitle.c_str(), -1, &subFont, Gdiplus::PointF(rect.X + 20.0f, rect.Y + 38.0f), &textMuted);
        topOffset = 76.0f;
    } else if (!spec.subtitle.empty()) {
        g.DrawString(spec.subtitle.c_str(), -1, &subFont, Gdiplus::PointF(rect.X + 10.0f, rect.Y + 2.0f), &textMuted);
        topOffset = 20.0f;
    }

    if (!data.valid || spec.series.empty()) {
        Gdiplus::StringFormat sf;
        sf.SetAlignment(Gdiplus::StringAlignmentCenter);
        sf.SetLineAlignment(Gdiplus::StringAlignmentCenter);
        Gdiplus::RectF msgRc(rect.X + 12.0f, rect.Y + topOffset, rect.Width - 24.0f, rect.Height - topOffset - 12.0f);
        g.DrawString(data.statusNote.c_str(), -1, &subFont, msgRc, &sf, &textMuted);
        return;
    }

    float padL = isExport ? 78.0f : 56.0f;
    float padR = isExport ? 32.0f : 16.0f;
    float padT = topOffset + (isExport ? 28.0f : 18.0f);
    float padB = isExport ? 58.0f : 38.0f;

    float plotW = (std::max)(40.0f, rect.Width - padL - padR);
    float plotH = (std::max)(40.0f, rect.Height - padT - padB);
    Gdiplus::RectF plotRc(rect.X + padL, rect.Y + padT, plotW, plotH);

    // Determine data bounds
    double minX = 0.0, maxX = 1.0, minY = 0.0, maxY = 1.0;
    bool first = true;
    for (const auto& s : spec.series) {
        for (const auto& p : s.points) {
            if (first) {
                minX = maxX = p.x;
                minY = maxY = p.y;
                first = false;
            } else {
                minX = (std::min)(minX, p.x);
                maxX = (std::max)(maxX, p.x);
                minY = (std::min)(minY, p.y);
                maxY = (std::max)(maxY, p.y);
            }
        }
    }
    if (!spec.drawZeroLineY) {
        minY = (std::min)(0.0, minY);
    }
    double spanX = (std::max)(1e-6, maxX - minX);
    double spanY = (std::max)(1e-6, maxY - minY);
    maxX += spanX * 0.04;
    maxY += spanY * 0.10;
    if (minY < 0.0) minY -= spanY * 0.10;
    spanX = maxX - minX;
    spanY = maxY - minY;

    auto mapX = [&](double x) -> float {
        return plotRc.X + static_cast<float>((x - minX) / spanX) * plotRc.Width;
    };
    auto mapY = [&](double y) -> float {
        return plotRc.Y + plotRc.Height - static_cast<float>((y - minY) / spanY) * plotRc.Height;
    };

    // Gridlines & ticks
    Gdiplus::Pen gridPen(Gdiplus::Color(229, 231, 235), 1.0f);
    Gdiplus::Pen axisPen(Gdiplus::Color(107, 114, 128), 1.2f);
    Gdiplus::Pen zeroPen(Gdiplus::Color(156, 163, 175), 1.0f);
    zeroPen.SetDashStyle(Gdiplus::DashStyleDot);

    constexpr int kTicks = 4;
    Gdiplus::StringFormat rightFmt;
    rightFmt.SetAlignment(Gdiplus::StringAlignmentFar);
    rightFmt.SetLineAlignment(Gdiplus::StringAlignmentCenter);

    Gdiplus::StringFormat centerTopFmt;
    centerTopFmt.SetAlignment(Gdiplus::StringAlignmentCenter);
    centerTopFmt.SetLineAlignment(Gdiplus::StringAlignmentNear);

    for (int i = 0; i <= kTicks; ++i) {
        double frac = static_cast<double>(i) / kTicks;
        double yVal = minY + frac * spanY;
        float py = mapY(yVal);
        g.DrawLine(&gridPen, plotRc.X, py, plotRc.X + plotRc.Width, py);
        std::wstring lbl = FmtNum(yVal, (spanY < 10.0) ? 2 : 1);
        g.DrawString(lbl.c_str(), -1, &axisFont, Gdiplus::RectF(rect.X + 2.0f, py - 9.0f, padL - 8.0f, 18.0f), &rightFmt, &textMuted);

        double xVal = minX + frac * spanX;
        float px = mapX(xVal);
        g.DrawLine(&gridPen, px, plotRc.Y, px, plotRc.Y + plotRc.Height);
        std::wstring xLbl = FmtNum(xVal, (spanX < 5.0) ? 2 : 1);
        g.DrawString(xLbl.c_str(), -1, &axisFont, Gdiplus::RectF(px - 28.0f, plotRc.Y + plotRc.Height + 3.0f, 56.0f, 16.0f), &centerTopFmt, &textMuted);
    }

    if (spec.drawZeroLineY && minY < 0.0 && maxY > 0.0) {
        float zy = mapY(0.0);
        g.DrawLine(&zeroPen, plotRc.X, zy, plotRc.X + plotRc.Width, zy);
    }

    // X markers (e.g. Vs, Va, Vc, Vd)
    Gdiplus::Pen markerPen(Gdiplus::Color(180, 190, 200), 1.0f);
    markerPen.SetDashStyle(Gdiplus::DashStyleDash);
    for (const auto& mk : spec.xMarkers) {
        if (mk.first < minX || mk.first > maxX) continue;
        float mx = mapX(mk.first);
        g.DrawLine(&markerPen, mx, plotRc.Y, mx, plotRc.Y + plotRc.Height);
        g.DrawString(mk.second.c_str(), -1, &axisFont, Gdiplus::PointF(mx + 2.0f, plotRc.Y + 2.0f), &textMuted);
    }

    // Plot curves clipped to plotRc
    Gdiplus::GraphicsState state = g.Save();
    g.SetClip(plotRc);
    for (const auto& s : spec.series) {
        if (s.points.size() < 2) continue;
        std::vector<Gdiplus::PointF> pts;
        pts.reserve(s.points.size());
        for (const auto& p : s.points) {
            pts.emplace_back(mapX(p.x), mapY(p.y));
        }
        Gdiplus::Pen pen(s.color, isExport ? s.width * 1.25f : s.width);
        pen.SetDashStyle(s.dash);
        pen.SetLineJoin(Gdiplus::LineJoinRound);
        g.DrawLines(&pen, pts.data(), static_cast<INT>(pts.size()));
    }
    g.Restore(state);

    // Axes box
    g.DrawRectangle(&axisPen, plotRc);

    // Axis titles
    g.DrawString(spec.xLabel.c_str(), -1, &axisTitleFont,
                 Gdiplus::RectF(plotRc.X, plotRc.Y + plotRc.Height + (isExport ? 26.0f : 19.0f), plotRc.Width, 20.0f),
                 &centerTopFmt, &textDark);

    // Y axis title rotated 90 deg
    Gdiplus::GraphicsState yTitleState = g.Save();
    g.TranslateTransform(rect.X + (isExport ? 12.0f : 5.0f), plotRc.Y + plotRc.Height * 0.5f);
    g.RotateTransform(-90.0f);
    Gdiplus::StringFormat yTitleFmt;
    yTitleFmt.SetAlignment(Gdiplus::StringAlignmentCenter);
    yTitleFmt.SetLineAlignment(Gdiplus::StringAlignmentNear);
    g.DrawString(spec.yLabel.c_str(), -1, &axisTitleFont, Gdiplus::PointF(0.0f, 0.0f), &yTitleFmt, &textDark);
    g.Restore(yTitleState);

    // Legend in top-right of plot area if > 1 series (or even 1 series)
    if (!spec.series.empty()) {
        float lx = plotRc.X + plotRc.Width - (isExport ? 145.0f : 108.0f);
        float ly = plotRc.Y + 8.0f;
        float rowH = isExport ? 20.0f : 15.0f;
        float boxH = static_cast<float>(spec.series.size()) * rowH + 8.0f;
        Gdiplus::RectF legRc(lx, ly, isExport ? 136.0f : 102.0f, boxH);
        Gdiplus::SolidBrush legBg(Gdiplus::Color(235, 255, 255, 255));
        Gdiplus::Pen legBorder(Gdiplus::Color(215, 220, 226), 1.0f);
        g.FillRectangle(&legBg, legRc);
        g.DrawRectangle(&legBorder, legRc);

        for (size_t i = 0; i < spec.series.size(); ++i) {
            float cy = ly + 4.0f + static_cast<float>(i) * rowH + rowH * 0.5f;
            Gdiplus::Pen lp(spec.series[i].color, 2.0f);
            lp.SetDashStyle(spec.series[i].dash);
            g.DrawLine(&lp, lx + 6.0f, cy, lx + 22.0f, cy);
            g.DrawString(spec.series[i].label.c_str(), -1, &axisFont,
                         Gdiplus::PointF(lx + 26.0f, cy - (isExport ? 8.0f : 7.0f)), &textDark);
        }
    }
}

bool GetPngEncoderClsid(CLSID& outClsid) {
    UINT num = 0;
    UINT size = 0;
    Gdiplus::GetImageEncodersSize(&num, &size);
    if (size == 0) return false;

    std::unique_ptr<BYTE[]> buf(new BYTE[size]);
    auto* encoders = reinterpret_cast<Gdiplus::ImageCodecInfo*>(buf.get());
    if (Gdiplus::GetImageEncoders(num, size, encoders) != Gdiplus::Ok) return false;

    for (UINT i = 0; i < num; ++i) {
        if (wcscmp(encoders[i].MimeType, L"image/png") == 0) {
            outClsid = encoders[i].Clsid;
            return true;
        }
    }
    return false;
}

} // namespace

LoadsChartsPanel::LoadsChartsPanel() = default;

LoadsChartsPanel::~LoadsChartsPanel() {
    if (fontUi_) DeleteObject(fontUi_);
    if (fontBold_) DeleteObject(fontBold_);
}

ATOM LoadsChartsPanel::RegisterPanelClass(HINSTANCE hInstance) {
    WNDCLASSEXW wc = {};
    wc.cbSize = sizeof(wc);
    wc.style = CS_HREDRAW | CS_VREDRAW;
    wc.lpfnWndProc = LoadsChartsPanel::WndProc;
    wc.hInstance = hInstance;
    wc.hCursor = LoadCursor(nullptr, IDC_ARROW);
    wc.hbrBackground = nullptr;
    wc.lpszClassName = kLoadsChartsClass;
    return RegisterClassExW(&wc);
}

bool LoadsChartsPanel::Create(HWND parent, HINSTANCE hInstance, int x, int y, int width, int height) {
    hInstance_ = hInstance;
    RegisterPanelClass(hInstance);

    hwnd_ = CreateWindowExW(
        0,
        kLoadsChartsClass,
        L"",
        WS_CHILD | WS_CLIPCHILDREN, // hidden initially until user switches to Gráficos de Cargas
        x, y, width, height,
        parent,
        nullptr,
        hInstance,
        this);
    return hwnd_ != nullptr;
}

void LoadsChartsPanel::SetChartsData(const LoadsChartsData& data) {
    data_ = data;
    for (int i = 0; i < kChartCount; ++i) {
        if (btnExport_[i]) {
            EnableWindow(btnExport_[i], data_.valid ? TRUE : FALSE);
        }
    }
    if (hwnd_) {
        InvalidateRect(hwnd_, nullptr, FALSE);
    }
}

LRESULT CALLBACK LoadsChartsPanel::WndProc(HWND hwnd, UINT msg, WPARAM wParam, LPARAM lParam) {
    LoadsChartsPanel* self = nullptr;
    if (msg == WM_NCCREATE) {
        auto* cs = reinterpret_cast<CREATESTRUCTW*>(lParam);
        self = static_cast<LoadsChartsPanel*>(cs->lpCreateParams);
        SetWindowLongPtrW(hwnd, GWLP_USERDATA, reinterpret_cast<LONG_PTR>(self));
        self->hwnd_ = hwnd;
    } else {
        self = reinterpret_cast<LoadsChartsPanel*>(GetWindowLongPtrW(hwnd, GWLP_USERDATA));
    }
    if (self) {
        return self->HandleMessage(msg, wParam, lParam);
    }
    return DefWindowProcW(hwnd, msg, wParam, lParam);
}

LRESULT LoadsChartsPanel::HandleMessage(UINT msg, WPARAM wParam, LPARAM lParam) {
    switch (msg) {
    case WM_CREATE:
        OnCreate();
        return 0;
    case WM_SIZE:
        OnSize(LOWORD(lParam), HIWORD(lParam));
        return 0;
    case WM_COMMAND:
        OnCommand(LOWORD(wParam));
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

void LoadsChartsPanel::OnCreate() {
    fontUi_ = CreateFontW(
        -13, 0, 0, 0, FW_NORMAL, FALSE, FALSE, FALSE,
        DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS, CLEARTYPE_QUALITY,
        DEFAULT_PITCH | FF_DONTCARE, L"Segoe UI");
    fontBold_ = CreateFontW(
        -13, 0, 0, 0, FW_SEMIBOLD, FALSE, FALSE, FALSE,
        DEFAULT_CHARSET, OUT_DEFAULT_PRECIS, CLIP_DEFAULT_PRECIS, CLEARTYPE_QUALITY,
        DEFAULT_PITCH | FF_DONTCARE, L"Segoe UI");

    btnCalc_ = CreateWindowExW(
        0, L"BUTTON", L"Calcular Gráficos",
        WS_CHILD | WS_VISIBLE | BS_PUSHBUTTON,
        0, 0, 130, 26,
        hwnd_, reinterpret_cast<HMENU>(static_cast<INT_PTR>(kIdBtnCalcCharts)), hInstance_, nullptr);
    SendMessageW(btnCalc_, WM_SETFONT, reinterpret_cast<WPARAM>(fontBold_), TRUE);

    for (int i = 0; i < kChartCount; ++i) {
        btnExport_[i] = CreateWindowExW(
            0, L"BUTTON", L"Exportar PNG",
            WS_CHILD | WS_VISIBLE | BS_PUSHBUTTON,
            0, 0, 96, 22,
            hwnd_, reinterpret_cast<HMENU>(static_cast<INT_PTR>(kIdBtnExportBase + i)), hInstance_, nullptr);
        SendMessageW(btnExport_[i], WM_SETFONT, reinterpret_cast<WPARAM>(fontUi_), TRUE);
        EnableWindow(btnExport_[i], FALSE);
    }
}

void LoadsChartsPanel::OnSize(int width, int height) {
    LayoutControls(width, height);
}

RECT LoadsChartsPanel::GetCardRect(int index, int totalWidth, int totalHeight) const {
    int margin = 10;
    int gap = 10;
    int top = kHeaderHeight + margin;
    int availW = (std::max)(120, totalWidth - 2 * margin - gap);
    int availH = (std::max)(120, totalHeight - top - margin - gap);

    int cardW = availW / 2;
    int cardH = availH / 2;
    int col = index % 2;
    int row = index / 2;

    int x0 = margin + col * (cardW + gap);
    int y0 = top + row * (cardH + gap);
    return {x0, y0, x0 + cardW, y0 + cardH};
}

void LoadsChartsPanel::LayoutControls(int width, int height) {
    if (btnCalc_) {
        MoveWindow(btnCalc_, (std::max)(10, width - 146), 7, 136, 26, TRUE);
    }
    for (int i = 0; i < kChartCount; ++i) {
        if (btnExport_[i]) {
            RECT card = GetCardRect(i, width, height);
            MoveWindow(btnExport_[i], (std::max)(card.left + 8, card.right - 102), card.top + 5, 94, 22, TRUE);
        }
    }
}

void LoadsChartsPanel::OnCommand(int cmdId) {
    if (cmdId == kIdBtnCalcCharts) {
        if (onCalculate_) {
            onCalculate_();
        }
        return;
    }
    if (cmdId >= kIdBtnExportBase && cmdId < kIdBtnExportBase + kChartCount) {
        PromptExportChart(cmdId - kIdBtnExportBase);
    }
}

void LoadsChartsPanel::PromptExportChart(int chartIndex) {
    if (!data_.valid || chartIndex < 0 || chartIndex >= kChartCount) return;

    ChartSpec spec = BuildChartSpec(data_, chartIndex);
    WCHAR fileName[MAX_PATH] = {};
    wcsncpy_s(fileName, spec.defaultFileName.c_str(), _TRUNCATE);

    OPENFILENAMEW ofn = {};
    ofn.lStructSize = sizeof(ofn);
    ofn.hwndOwner = hwnd_;
    ofn.lpstrFilter = L"Imagem PNG (*.png)\0*.png\0";
    ofn.lpstrFile = fileName;
    ofn.nMaxFile = MAX_PATH;
    ofn.Flags = OFN_OVERWRITEPROMPT | OFN_PATHMUSTEXIST;
    ofn.lpstrDefExt = L"png";

    if (GetSaveFileNameW(&ofn)) {
        if (!ExportChartPNG(chartIndex, fileName)) {
            MessageBoxW(hwnd_, L"Não foi possível salvar a imagem PNG do gráfico.", L"Erro", MB_ICONERROR);
        } else {
            MessageBoxW(hwnd_, L"Gráfico exportado em PNG com sucesso!", L"Exportar PNG", MB_ICONINFORMATION);
        }
    }
}

bool LoadsChartsPanel::ExportChartPNG(int chartIndex, const std::wstring& filePath) const {
    if (!data_.valid || chartIndex < 0 || chartIndex >= kChartCount) return false;

    CLSID pngClsid = {};
    if (!GetPngEncoderClsid(pngClsid)) return false;

    constexpr int kWidth = 1280;
    constexpr int kHeight = 800;

    Gdiplus::Bitmap bmp(kWidth, kHeight, PixelFormat32bppARGB);
    {
        Gdiplus::Graphics g(&bmp);
        DrawChartToGraphics(g, Gdiplus::RectF(0.0f, 0.0f, static_cast<float>(kWidth), static_cast<float>(kHeight)),
                            data_, chartIndex, true);
    }

    return bmp.Save(filePath.c_str(), &pngClsid, nullptr) == Gdiplus::Ok;
}

void LoadsChartsPanel::OnPaint() {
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

        HBRUSH bgBrush = CreateSolidBrush(kPanelBg);
        HBRUSH hdrBrush = CreateSolidBrush(kHeaderBg);
        HBRUSH cardHdrBrush = CreateSolidBrush(RGB(244, 247, 245));
        HPEN borderPen = CreatePen(PS_SOLID, 1, kBorderColor);

        FillRect(memDC, &rc, bgBrush);
        SetBkMode(memDC, TRANSPARENT);

        // Top section header
        RECT hdrRect{0, 0, rc.right, kHeaderHeight};
        FillRect(memDC, &hdrRect, hdrBrush);
        HPEN oldPen = static_cast<HPEN>(SelectObject(memDC, borderPen));
        MoveToEx(memDC, 0, kHeaderHeight - 1, nullptr);
        LineTo(memDC, rc.right, kHeaderHeight - 1);
        MoveToEx(memDC, 0, 0, nullptr);
        LineTo(memDC, 0, rc.bottom);

        HGDIOBJ oldFont = SelectObject(memDC, fontBold_);
        SetTextColor(memDC, kExcelGreen);
        RECT titleRc{12, 2, (std::max)(200, w - 160), 22};
        DrawTextW(memDC, L"Seção de Cargas — Gráficos Estruturais & Envelope V-n", -1, &titleRc,
                  DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS | DT_NOPREFIX);

        SelectObject(memDC, fontUi_);
        SetTextColor(memDC, RGB(90, 98, 108));
        RECT noteRc{12, 20, (std::max)(200, w - 160), kHeaderHeight - 2};
        DrawTextW(memDC, data_.statusNote.c_str(), -1, &noteRc,
                  DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS | DT_NOPREFIX);

        // Draw 4 chart cards
        {
            Gdiplus::Graphics g(memDC);
            for (int i = 0; i < kChartCount; ++i) {
                RECT card = GetCardRect(i, w, h);
                RECT cardHdr{card.left, card.top, card.right, card.top + kCardTitleHeight};
                FillRect(memDC, &cardHdr, cardHdrBrush);

                SelectObject(memDC, borderPen);
                MoveToEx(memDC, card.left, cardHdr.bottom, nullptr);
                LineTo(memDC, card.right, cardHdr.bottom);

                ChartSpec spec = BuildChartSpec(data_, i);
                SelectObject(memDC, fontBold_);
                SetTextColor(memDC, RGB(30, 34, 40));
                RECT cTitleRc{card.left + 10, card.top, (std::max)(card.left + 20, card.right - 108), cardHdr.bottom};
                DrawTextW(memDC, spec.title.c_str(), -1, &cTitleRc,
                          DT_LEFT | DT_VCENTER | DT_SINGLELINE | DT_END_ELLIPSIS | DT_NOPREFIX);

                Gdiplus::RectF plotArea(
                    static_cast<float>(card.left + 1),
                    static_cast<float>(cardHdr.bottom + 1),
                    static_cast<float>((std::max)(10L, card.right - card.left - 2)),
                    static_cast<float>((std::max)(10L, card.bottom - cardHdr.bottom - 2)));
                DrawChartToGraphics(g, plotArea, data_, i, false);

                SelectObject(memDC, borderPen);
                SelectObject(memDC, GetStockObject(NULL_BRUSH));
                Rectangle(memDC, card.left, card.top, card.right, card.bottom);
            }
        }

        BitBlt(hdc, 0, 0, w, h, memDC, 0, 0, SRCCOPY);

        SelectObject(memDC, oldFont);
        SelectObject(memDC, oldPen);
        DeleteObject(bgBrush);
        DeleteObject(hdrBrush);
        DeleteObject(cardHdrBrush);
        DeleteObject(borderPen);
        SelectObject(memDC, oldBmp);
        DeleteObject(bmp);
        DeleteDC(memDC);
    }

    EndPaint(hwnd_, &ps);
}

