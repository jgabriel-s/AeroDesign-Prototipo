#pragma once

#define WIN32_LEAN_AND_MEAN
#ifndef NOMINMAX
#define NOMINMAX
#endif
#include <windows.h>

#include <functional>
#include <string>

#include "LoadsCalculator.h"

class LoadsChartsPanel {
public:
    using CalculateCallback = std::function<void()>;

    LoadsChartsPanel();
    ~LoadsChartsPanel();

    bool Create(HWND parent, HINSTANCE hInstance, int x, int y, int width, int height);
    HWND GetHwnd() const { return hwnd_; }

    void SetOnCalculateRequested(CalculateCallback cb) { onCalculate_ = std::move(cb); }
    void SetChartsData(const LoadsChartsData& data);
    bool ExportChartPNG(int chartIndex, const std::wstring& filePath) const;

private:
    static constexpr int kChartCount = 4;

    static ATOM RegisterPanelClass(HINSTANCE hInstance);
    static LRESULT CALLBACK WndProc(HWND hwnd, UINT msg, WPARAM wParam, LPARAM lParam);

    LRESULT HandleMessage(UINT msg, WPARAM wParam, LPARAM lParam);
    void OnCreate();
    void OnSize(int width, int height);
    void OnCommand(int cmdId);
    void OnPaint();

    void LayoutControls(int width, int height);
    RECT GetCardRect(int index, int totalWidth, int totalHeight) const;
    void PromptExportChart(int chartIndex);

    HWND hwnd_ = nullptr;
    HINSTANCE hInstance_ = nullptr;
    HWND btnCalc_ = nullptr;
    HWND btnExport_[kChartCount] = {};
    HFONT fontUi_ = nullptr;
    HFONT fontBold_ = nullptr;

    LoadsChartsData data_;
    CalculateCallback onCalculate_;
};

