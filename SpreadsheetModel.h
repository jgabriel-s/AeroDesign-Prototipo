#pragma once

#include <string>
#include <vector>

struct CellCoord {
    int row = 0;
    int col = 0;

    bool operator==(const CellCoord& other) const {
        return row == other.row && col == other.col;
    }
};

struct CellRange {
    int startRow = 0;
    int startCol = 0;
    int endRow = 0;
    int endCol = 0;

    CellRange Normalized() const;
    bool Contains(int row, int col) const;
};

struct CellDisplay {
    std::wstring text;
    bool isNumeric = false;
    bool isFixed = false;
    bool hasMismatch = false;
    double numericValue = 0.0;
    double expectedValue = 0.0;
};

struct RangeStats {
    int count = 0;
    int numericCount = 0;
    double sum = 0.0;
    double average = 0.0;
};

struct CadMeasure {
    std::wstring id;
    std::wstring label;
    bool hasValue = false;
    double value = 0.0;
    bool hasMismatch = false;
    double calculatedValue = 0.0;
};

struct CadAreaTable {
    std::wstring id;
    std::wstring name;
    std::vector<CadMeasure> measures;
    int colWidths[2] = {280, 145};
    std::vector<int> rowHeights;
};

struct WingGeometryResult {
    bool valid = false;

    // Inputs
    double wingspan = 0.0;        // b (m)
    double rootChord = 0.0;       // cr (m)
    double tipChord = 0.0;        // ct (m)
    double sweepLE_deg = 0.0;     // Lambda_LE (deg)
    double dihedral_deg = 0.0;    // Gamma (deg)
    double twist_deg = 0.0;       // Geometric twist (deg)
    double incidence_deg = 0.0;   // Root incidence (deg)
    double thickness_pct = 12.0;  // t/c (%)

    // Auto-calculated outputs
    double area = 0.0;            // S (m^2)
    double aspectRatio = 0.0;     // AR
    double taperRatio = 0.0;      // lambda = ct / cr
    double mac = 0.0;             // CMA (m)
    double macY = 0.0;            // Spanwise CMA position from centerline (m)
    double macX = 0.0;            // Longitudinal CMA leading-edge offset (m)
    double sweepC4_deg = 0.0;     // Quarter-chord sweep (deg)
    double projectedSpan = 0.0;   // b * cos(Gamma) (m)
    double tipHeight = 0.0;       // (b/2) * sin(Gamma) (m)
    double oswaldE = 0.0;         // Estimated Oswald efficiency e
    double inducedFactorK = 0.0;  // k = 1 / (pi * AR * e)
    double wettedArea = 0.0;      // S_wet (m^2)

    bool hasWingLoading = false;
    double wingLoadingN = 0.0;    // W/S (N/m^2)
    double wingLoadingGdm2 = 0.0; // (g/dm^2)
};

struct CalculationChange {
    int areaIndex = 0;
    int row = 0;
    bool beforeHasValue = false;
    double beforeValue = 0.0;
    bool afterHasValue = false;
    double afterValue = 0.0;
};

struct CalculationSummary {
    int filledCount = 0;
    int mismatchCount = 0;
    std::vector<CalculationChange> autoFilledChanges;
};

class SpreadsheetModel {
public:
    static constexpr int kColMeasure = 0;
    static constexpr int kColValue = 1;
    static constexpr int kColCount = 2;

    SpreadsheetModel();

    int AreaCount() const { return static_cast<int>(areas_.size()); }
    int ActiveAreaIndex() const { return activeArea_; }
    void SetActiveArea(int index);

    const CadAreaTable& ActiveArea() const { return areas_[activeArea_]; }
    const CadAreaTable& GetArea(int index) const { return areas_[index]; }

    int RowCount() const;
    int ColCount() const { return kColCount; }

    bool IsCellEditable(int row, int col) const;
    std::wstring GetColHeaderText(int col) const;

    std::wstring GetRaw(int row, int col) const;
    bool TrySetValue(int row, int col, const std::wstring& input, std::wstring& outError);
    void SetStoredDouble(int areaIndex, int row, bool hasValue, double val);
    bool GetStoredDouble(int areaIndex, int row, double& outVal) const;
    bool GetMeasureById(const std::wstring& areaId, const std::wstring& measureId, double& outVal) const;
    void SetMeasureById(const std::wstring& areaId, const std::wstring& measureId, bool hasValue, double val);

    WingGeometryResult ComputeWingGeometry() const;

    CalculationSummary CalculateAndCheck();
    bool HasMismatch(int areaIndex, int row) const;
    bool GetMismatchExpected(int areaIndex, int row, double& outExpected) const;
    int MismatchCountInArea(int areaIndex) const;
    int TotalMismatchCount() const;
    void ClearAllMismatches();
    bool ApplySingleMismatch(int areaIndex, int row, CalculationChange& outChange);
    std::vector<CalculationChange> ApplyAllMismatches();

    CellDisplay GetDisplay(int row, int col) const;

    int GetColWidth(int col) const;
    void SetColWidth(int col, int width);

    int GetRowHeight(int row) const;
    void SetRowHeight(int row, int height);

    int FilledCountInActiveArea() const;
    RangeStats ComputeStats(const CellRange& range) const;

    void ClearActiveAreaValues();
    void ClearAllValues();
    void PopulateSampleValues();

    std::wstring ExportTSV(const CellRange& range) const;

    bool SaveCSV(const std::wstring& filePath) const;
    bool LoadCSV(const std::wstring& filePath);

    static bool TryParseDouble(const std::wstring& text, double& outValue);
    static std::wstring FormatDouble(double value);
    static std::wstring ColToName(int col);
    static bool ParseCellRef(const std::wstring& ref, int& outRow, int& outCol);
    static std::wstring FormatCoord(int row, int col);
    static std::wstring FormatRange(const CellRange& range);

private:
    void InitDefaultAreas();
    bool IsValidCell(int row, int col) const;
    bool FindMeasureIndices(const std::wstring& areaId, const std::wstring& measureId, int& outArea, int& outRow) const;
    static bool ValuesMatch(double actual, double expected);

    std::vector<CadAreaTable> areas_;
    int activeArea_ = 0;
};
