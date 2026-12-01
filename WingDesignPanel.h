#pragma once

#define WIN32_LEAN_AND_MEAN
#ifndef NOMINMAX
#define NOMINMAX
#endif
#include <windows.h>

#include "SpreadsheetModel.h"

class WingDesignPanel {
public:
    WingDesignPanel();
    ~WingDesignPanel();

    bool Create(HWND parent, HINSTANCE hInstance, int x, int y, int width, int height);
    HWND GetHwnd() const { return hwnd_; }

    void SetWingData(const WingGeometryResult& data);

private:
    static ATOM RegisterPanelClass(HINSTANCE hInstance);
    static LRESULT CALLBACK WndProc(HWND hwnd, UINT msg, WPARAM wParam, LPARAM lParam);

    LRESULT HandleMessage(UINT msg, WPARAM wParam, LPARAM lParam);
    void OnCreate();
    void OnPaint();

    void PaintPanel(HDC hdc, const RECT& clientRect);
    void PaintCanvas2D(HDC hdc, const RECT& canvasRect);
    void PaintPlanformView(HDC hdc, const RECT& rect);
    void PaintFrontView(HDC hdc, const RECT& rect);
    void PaintCalculatedMetrics(HDC hdc, const RECT& rect);

    HWND hwnd_ = nullptr;
    HFONT fontRegular_ = nullptr;
    HFONT fontBold_ = nullptr;
    HFONT fontSmall_ = nullptr;
    WingGeometryResult wing_;
};

