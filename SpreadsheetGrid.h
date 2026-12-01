#pragma once

#define WIN32_LEAN_AND_MEAN
#ifndef NOMINMAX
#define NOMINMAX
#endif
#include <windows.h>

#include <functional>
#include <string>
#include <vector>

#include "SpreadsheetModel.h"

class SpreadsheetGrid {
public:
    using StateChangedCallback = std::function<void()>;

    SpreadsheetGrid();
    ~SpreadsheetGrid();

    bool Create(HWND parent, HINSTANCE hInstance, int x, int y, int width, int height);
    HWND GetHwnd() const { return hwnd_; }

    SpreadsheetModel& Model() { return model_; }
    const SpreadsheetModel& Model() const { return model_; }

    void SetOnStateChanged(StateChangedCallback cb) { onStateChanged_ = std::move(cb); }

    void SwitchArea(int areaIndex);
    int ActiveAreaIndex() const { return model_.ActiveAreaIndex(); }

    CellCoord ActiveCell() const { return active_; }
    CellRange SelectionRange() const;
    bool IsEditing() const { return isEditing_; }
    bool IsActiveCellEditable() const;
    bool HasSelectedMismatch() const;
    std::wstring CurrentFormulaText() const;
    const std::wstring& StatusMessage() const { return statusMessage_; }

    void SelectCell(int row, int col, bool extendSelection = false);
    bool SelectByReference(const std::wstring& refText);

    void RunCalculations();
    void UpdateSelectedMismatch();
    void UpdateAllMismatches();
    void UpdateMismatchAtRow(int row);

    void ClearActiveArea();
    void ClearAll();
    void ClearSelection();
    void CopySelection();
    void CutSelection();
    void PasteClipboard();
    void Undo();
    void Redo();

    bool LoadCSV(const std::wstring& path);
    bool SaveCSV(const std::wstring& path) const;
    void PopulateSampleData();

private:
    enum class DragMode {
        None,
        SelectingCells,
        SelectingRows,
        SelectingCols,
        ResizingCol,
        ResizingRow
    };

    struct DoubleSnapshot {
        int areaIndex = 0;
        int row = 0;
        bool beforeHasValue = false;
        double beforeValue = 0.0;
        bool afterHasValue = false;
        double afterValue = 0.0;
    };

    struct UndoEntry {
        std::vector<DoubleSnapshot> changes;
    };

    static ATOM RegisterGridClass(HINSTANCE hInstance);
    static LRESULT CALLBACK WndProc(HWND hwnd, UINT msg, WPARAM wParam, LPARAM lParam);
    static LRESULT CALLBACK InlineEditSubclassProc(
        HWND hwnd, UINT msg, WPARAM wParam, LPARAM lParam, UINT_PTR uIdSubclass, DWORD_PTR dwRefData);

    LRESULT HandleMessage(UINT msg, WPARAM wParam, LPARAM lParam);
    void OnCreate();
    void OnSize(int width, int height);
    void OnPaint();
    void OnLButtonDown(int x, int y, WPARAM keys);
    void OnRButtonUp(int x, int y);
    void OnLButtonDblClk(int x, int y);
    void OnMouseMove(int x, int y);
    void OnLButtonUp(int x, int y);
    void OnKeyDown(WPARAM vk);
    void OnChar(wchar_t ch);
    void OnHScroll(WPARAM wParam);
    void OnVScroll(WPARAM wParam);
    void OnMouseWheel(short delta, WPARAM keys);
    void OnSetCursor(int x, int y);

    void PaintGrid(HDC hdc, const RECT& clientRect);
    void DrawCellText(HDC hdc, const RECT& rect, const CellDisplay& disp);

    void UpdateScrollBars();
    void EnsureCellVisible(int row, int col);

    int TotalContentWidth() const;
    int TotalContentHeight() const;
    int ColLeftX(int col) const;
    int RowTopY(int row) const;
    RECT GetCellRect(int row, int col) const;
    RECT GetUpdateBadgeRect(int row) const;

    bool HitTestColDivider(int x, int y, int& outCol) const;
    bool HitTestRowDivider(int x, int y, int& outRow) const;
    bool HitTestCell(int x, int y, int& outRow, int& outCol) const;
    bool HitTestUpdateBadge(int x, int y, int& outRow) const;
    int HitTestColHeader(int x) const;
    int HitTestRowHeader(int y) const;
    void AutoFitColumn(int col);

    void BeginInlineEdit(const std::wstring& initialText, bool selectAllText);
    void CommitInlineEdit(int moveRowDelta, int moveColDelta);
    void CancelInlineEdit();

    bool TryApplyDoubleInput(int row, int col, const std::wstring& text, DoubleSnapshot& outSnap);
    void RecordUndo(std::vector<DoubleSnapshot> changes);
    void UpdateMismatchStatusForActive();
    void NotifyStateChanged();

    HWND hwnd_ = nullptr;
    HWND inlineEdit_ = nullptr;
    HINSTANCE hInstance_ = nullptr;
    HFONT fontRegular_ = nullptr;
    HFONT fontBold_ = nullptr;
    HFONT fontBadge_ = nullptr;

    SpreadsheetModel model_;
    CellCoord active_{0, SpreadsheetModel::kColValue};
    CellCoord anchor_{0, SpreadsheetModel::kColValue};
    CellCoord focus_{0, SpreadsheetModel::kColValue};

    int scrollX_ = 0;
    int scrollY_ = 0;
    int clientW_ = 0;
    int clientH_ = 0;

    int rowHeaderWidth_ = 40;
    int colHeaderHeight_ = 28;

    DragMode dragMode_ = DragMode::None;
    int resizeIndex_ = -1;
    int resizeStartPos_ = 0;
    int resizeStartSize_ = 0;

    bool isEditing_ = false;
    std::wstring editOriginalValue_;
    std::wstring statusMessage_;

    std::vector<UndoEntry> undoStack_;
    std::vector<UndoEntry> redoStack_;
    StateChangedCallback onStateChanged_;
};
