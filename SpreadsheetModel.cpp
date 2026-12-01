#include "SpreadsheetModel.h"

#define WIN32_LEAN_AND_MEAN
#ifndef NOMINMAX
#define NOMINMAX
#endif
#include <windows.h>

#include <algorithm>
#include <cmath>
#include <cwctype>
#include <fstream>
#include <sstream>

namespace {

constexpr int kDefaultRowHeight = 26;
constexpr int kMinColWidth = 80;
constexpr int kMaxColWidth = 600;
constexpr int kMinRowHeight = 18;
constexpr int kMaxRowHeight = 200;
constexpr double kPi = 3.14159265358979323846;
constexpr double kGravity = 9.80665;
constexpr double kAirDensity = 1.225;
constexpr double kKinematicViscosity = 1.4607e-5;

std::wstring Trim(const std::wstring& s) {
    size_t start = 0;
    while (start < s.size() && iswspace(s[start])) {
        ++start;
    }
    size_t end = s.size();
    while (end > start && iswspace(s[end - 1])) {
        --end;
    }
    return s.substr(start, end - start);
}

std::string WideToUtf8(const std::wstring& w) {
    if (w.empty()) return {};
    int size = WideCharToMultiByte(CP_UTF8, 0, w.data(), static_cast<int>(w.size()), nullptr, 0, nullptr, nullptr);
    if (size <= 0) return {};
    std::string out(size, '\0');
    WideCharToMultiByte(CP_UTF8, 0, w.data(), static_cast<int>(w.size()), &out[0], size, nullptr, nullptr);
    return out;
}

std::wstring Utf8ToWide(const std::string& s) {
    if (s.empty()) return {};
    int size = MultiByteToWideChar(CP_UTF8, 0, s.data(), static_cast<int>(s.size()), nullptr, 0);
    if (size <= 0) return {};
    std::wstring out(size, L'\0');
    MultiByteToWideChar(CP_UTF8, 0, s.data(), static_cast<int>(s.size()), &out[0], size);
    return out;
}

CadAreaTable MakeArea(const std::wstring& id, const std::wstring& name, std::vector<CadMeasure> measures) {
    CadAreaTable area;
    area.id = id;
    area.name = name;
    area.measures = std::move(measures);
    area.rowHeights.assign(area.measures.size(), kDefaultRowHeight);
    return area;
}

} // namespace

CellRange CellRange::Normalized() const {
    return {
        std::min(startRow, endRow),
        std::min(startCol, endCol),
        std::max(startRow, endRow),
        std::max(startCol, endCol)
    };
}

bool CellRange::Contains(int row, int col) const {
    CellRange norm = Normalized();
    return row >= norm.startRow && row <= norm.endRow &&
           col >= norm.startCol && col <= norm.endCol;
}

SpreadsheetModel::SpreadsheetModel() {
    InitDefaultAreas();
}

void SpreadsheetModel::InitDefaultAreas() {
    areas_.clear();

    areas_.push_back(MakeArea(L"asa", L"Asa", {
        {L"envergadura", L"Envergadura b (m)", true, 2.00},
        {L"corda_raiz", L"Corda da Raiz cr (m)", true, 0.34},
        {L"corda_ponta", L"Corda da Ponta ct (m)", true, 0.20},
        {L"enflechamento_le", L"Enflechamento B.A. (°)", true, 5.0},
        {L"diedro", L"Ângulo de Diedro Γ (°)", true, 3.0},
        {L"incidencia", L"Incidência na Raiz (°)", true, 2.0},
        {L"torcao", L"Torção Geométrica (°)", true, -1.5},
        {L"espessura_tc", L"Espessura Relativa t/c (%)", true, 12.0}
    }));

    areas_.push_back(MakeArea(L"geral", L"Geral", {
        {L"envergadura", L"Envergadura da Asa (m)"},
        {L"corda_raiz", L"Corda da Raiz (m)"},
        {L"corda_ponta", L"Corda da Ponta (m)"},
        {L"cma", L"Corda Média Aerodinâmica - CMA (m)"},
        {L"area_alar", L"Área Alar (m²)"},
        {L"alongamento", L"Alongamento - AR"},
        {L"comp_fuselagem", L"Comprimento da Fuselagem (m)"},
        {L"massa_vazia", L"Massa Vazia (kg)"},
        {L"carga_paga", L"Carga Paga Alvo (kg)"},
        {L"mtow", L"Massa Máx. de Decolagem - MTOW (kg)"},
        {L"pos_cg", L"Posição do CG (% CMA)"}
    }));

    areas_.push_back(MakeArea(L"aerodinamica", L"Aerodinâmica", {
        {L"cl_max", L"Coef. de Sustentação Máx. (CLmax)"},
        {L"cl_cruzeiro", L"Coef. de Sustentação de Cruzeiro (CL)"},
        {L"cd0", L"Coef. de Arrasto Parasita (CD0)"},
        {L"oswald", L"Fator de Eficiência de Oswald (e)"},
        {L"v_estol", L"Velocidade de Estol (m/s)"},
        {L"v_cruzeiro", L"Velocidade de Cruzeiro (m/s)"},
        {L"reynolds", L"Número de Reynolds"},
        {L"incidencia_asa", L"Ângulo de Incidência da Asa (°)"},
        {L"angulo_estol", L"Ângulo de Estol (°)"},
        {L"razao_ld_max", L"Razão L/D Máxima"}
    }));

    areas_.push_back(MakeArea(L"cargas", L"Cargas", {
        {L"fator_carga_pos", L"Fator de Carga Máximo (+n)"},
        {L"fator_carga_neg", L"Fator de Carga Mínimo (-n)"},
        {L"fator_seguranca", L"Fator de Segurança Estrutural"},
        {L"carga_alar", L"Carga Alar (N/m²)"},
        {L"sustentacao_max", L"Sustentação Máxima na Asa (N)"},
        {L"momento_fletor_raiz", L"Momento Fletor na Raiz da Asa (N·m)"},
        {L"cortante_raiz", L"Força Cortante na Raiz da Asa (N)"},
        {L"carga_trem_pouso", L"Carga de Impacto no Trem de Pouso (N)"},
        {L"torque_torcao_asa", L"Momento Torsor na Asa (N·m)"}
    }));

    areas_.push_back(MakeArea(L"propulsao", L"Propulsão", {
        {L"empuxo_estatico", L"Empuxo Estático (N)"},
        {L"potencia_motor", L"Potência Máxima do Motor (W)"},
        {L"rpm_max", L"Rotação Máxima (RPM)"},
        {L"diametro_helice", L"Diâmetro da Hélice (pol)"},
        {L"passo_helice", L"Passo da Hélice (pol)"},
        {L"tensao_bateria", L"Tensão da Bateria (V)"},
        {L"capacidade_bateria", L"Capacidade da Bateria (mAh)"},
        {L"corrente_max", L"Corrente Máxima Contínua (A)"},
        {L"relacao_tw", L"Relação Empuxo/Peso (T/W)"}
    }));

    areas_.push_back(MakeArea(L"estabilidade", L"Estabilidade", {
        {L"area_eh", L"Área do Estabilizador Horizontal (m²)"},
        {L"braco_eh", L"Braço do Estab. Horizontal (m)"},
        {L"volume_cauda_h", L"Volume de Cauda Horizontal (Vh)"},
        {L"area_ev", L"Área do Estabilizador Vertical (m²)"},
        {L"braco_ev", L"Braço do Estab. Vertical (m)"},
        {L"volume_cauda_v", L"Volume de Cauda Vertical (Vv)"},
        {L"margem_estatica", L"Margem Estática (% CMA)"},
        {L"deflexao_profundor", L"Deflexão Máx. de Profundor (°)"},
        {L"deflexao_aileron", L"Deflexão Máx. de Aileron (°)"},
        {L"deflexao_leme", L"Deflexão Máx. de Leme (°)"}
    }));

    activeArea_ = 0;
}

void SpreadsheetModel::SetActiveArea(int index) {
    if (index >= 0 && index < static_cast<int>(areas_.size())) {
        activeArea_ = index;
    }
}

int SpreadsheetModel::RowCount() const {
    return static_cast<int>(areas_[activeArea_].measures.size());
}

bool SpreadsheetModel::IsValidCell(int row, int col) const {
    return col >= 0 && col < kColCount && row >= 0 && row < RowCount();
}

bool SpreadsheetModel::IsCellEditable(int row, int col) const {
    return col == kColValue && row >= 0 && row < RowCount();
}

std::wstring SpreadsheetModel::GetColHeaderText(int col) const {
    if (col == kColMeasure) return L"A · Medida (Fixa)";
    if (col == kColValue) return L"B · Valor (double)";
    return ColToName(col);
}

std::wstring SpreadsheetModel::GetRaw(int row, int col) const {
    if (!IsValidCell(row, col)) return L"";
    const CadMeasure& m = areas_[activeArea_].measures[row];
    if (col == kColMeasure) {
        return m.label;
    }
    if (!m.hasValue) {
        return L"";
    }
    return FormatDouble(m.value);
}

bool SpreadsheetModel::TrySetValue(int row, int col, const std::wstring& input, std::wstring& outError) {
    if (!IsValidCell(row, col)) {
        outError = L"Célula fora dos limites.";
        return false;
    }
    if (col == kColMeasure) {
        outError = L"A primeira coluna (Medida) é fixa e não pode ser editada.";
        return false;
    }

    CadMeasure& m = areas_[activeArea_].measures[row];
    std::wstring trimmed = Trim(input);
    if (trimmed.empty()) {
        m.hasValue = false;
        m.value = 0.0;
        m.hasMismatch = false;
        m.calculatedValue = 0.0;
        outError.clear();
        return true;
    }

    double parsed = 0.0;
    if (!TryParseDouble(trimmed, parsed)) {
        outError = L"Valor inválido: informe um número real (double), ex: 1.85 ou 1,85.";
        return false;
    }

    m.hasValue = true;
    m.value = parsed;
    m.hasMismatch = false;
    m.calculatedValue = 0.0;
    outError.clear();
    return true;
}

void SpreadsheetModel::SetStoredDouble(int areaIndex, int row, bool hasValue, double val) {
    if (areaIndex < 0 || areaIndex >= static_cast<int>(areas_.size())) return;
    auto& measures = areas_[areaIndex].measures;
    if (row < 0 || row >= static_cast<int>(measures.size())) return;
    measures[row].hasValue = hasValue;
    measures[row].value = hasValue ? val : 0.0;
    measures[row].hasMismatch = false;
    measures[row].calculatedValue = 0.0;
}

bool SpreadsheetModel::GetStoredDouble(int areaIndex, int row, double& outVal) const {
    if (areaIndex < 0 || areaIndex >= static_cast<int>(areas_.size())) return false;
    const auto& measures = areas_[areaIndex].measures;
    if (row < 0 || row >= static_cast<int>(measures.size())) return false;
    if (!measures[row].hasValue) return false;
    outVal = measures[row].value;
    return true;
}

bool SpreadsheetModel::FindMeasureIndices(const std::wstring& areaId, const std::wstring& measureId, int& outArea, int& outRow) const {
    for (int a = 0; a < static_cast<int>(areas_.size()); ++a) {
        if (areas_[a].id == areaId) {
            for (int r = 0; r < static_cast<int>(areas_[a].measures.size()); ++r) {
                if (areas_[a].measures[r].id == measureId) {
                    outArea = a;
                    outRow = r;
                    return true;
                }
            }
            return false;
        }
    }
    return false;
}

bool SpreadsheetModel::GetMeasureById(const std::wstring& areaId, const std::wstring& measureId, double& outVal) const {
    int a = 0, r = 0;
    if (!FindMeasureIndices(areaId, measureId, a, r)) return false;
    const auto& m = areas_[a].measures[r];
    if (!m.hasValue) return false;
    outVal = m.value;
    return true;
}

void SpreadsheetModel::SetMeasureById(const std::wstring& areaId, const std::wstring& measureId, bool hasValue, double val) {
    int a = 0, r = 0;
    if (!FindMeasureIndices(areaId, measureId, a, r)) return;
    auto& m = areas_[a].measures[r];
    m.hasValue = hasValue;
    m.value = hasValue ? val : 0.0;
    m.hasMismatch = false;
    m.calculatedValue = 0.0;
}

bool SpreadsheetModel::ValuesMatch(double actual, double expected) {
    double tol = std::max(1e-4, std::abs(expected) * 1e-3);
    return std::abs(actual - expected) <= tol;
}

WingGeometryResult SpreadsheetModel::ComputeWingGeometry() const {
    WingGeometryResult res;

    if (!GetMeasureById(L"asa", L"envergadura", res.wingspan) ||
        !GetMeasureById(L"asa", L"corda_raiz", res.rootChord) ||
        !GetMeasureById(L"asa", L"corda_ponta", res.tipChord)) {
        return res;
    }

    if (res.wingspan <= 0.0 || res.rootChord <= 0.0 || res.tipChord < 0.0) {
        return res;
    }

    GetMeasureById(L"asa", L"enflechamento_le", res.sweepLE_deg);
    GetMeasureById(L"asa", L"diedro", res.dihedral_deg);
    GetMeasureById(L"asa", L"torcao", res.twist_deg);
    GetMeasureById(L"asa", L"incidencia", res.incidence_deg);
    if (!GetMeasureById(L"asa", L"espessura_tc", res.thickness_pct) || res.thickness_pct <= 0.0) {
        res.thickness_pct = 12.0;
    }

    double sweepClamped = std::clamp(res.sweepLE_deg, -65.0, 65.0);
    double dihedralClamped = std::clamp(res.dihedral_deg, -45.0, 45.0);
    double sweepRad = sweepClamped * kPi / 180.0;
    double dihedralRad = dihedralClamped * kPi / 180.0;

    res.taperRatio = res.tipChord / res.rootChord;
    res.area = 0.5 * res.wingspan * (res.rootChord + res.tipChord);
    if (res.area <= 0.0) return res;

    res.aspectRatio = (res.wingspan * res.wingspan) / res.area;

    double lambda = res.taperRatio;
    res.mac = (2.0 / 3.0) * res.rootChord * ((1.0 + lambda + lambda * lambda) / (1.0 + lambda));
    res.macY = (res.wingspan / 6.0) * ((1.0 + 2.0 * lambda) / (1.0 + lambda));
    res.macX = res.macY * std::tan(sweepRad);

    double tanC4 = std::tan(sweepRad) + (res.tipChord - res.rootChord) / (2.0 * res.wingspan);
    res.sweepC4_deg = std::atan(tanC4) * 180.0 / kPi;

    res.projectedSpan = res.wingspan * std::cos(dihedralRad);
    res.tipHeight = (0.5 * res.wingspan) * std::sin(dihedralRad);

    double eRaw = (std::abs(sweepClamped) < 30.0)
                      ? (1.78 * (1.0 - 0.045 * std::pow(res.aspectRatio, 0.68)) - 0.64)
                      : (4.61 * (1.0 - 0.045 * std::pow(res.aspectRatio, 0.68)) * std::pow(std::cos(sweepRad), 0.15) - 3.1);
    res.oswaldE = std::clamp(eRaw, 0.45, 0.98);
    res.inducedFactorK = 1.0 / (kPi * res.aspectRatio * res.oswaldE);

    res.wettedArea = res.area * (1.977 + 0.52 * (res.thickness_pct / 100.0));

    double mtow = 0.0;
    if (GetMeasureById(L"geral", L"mtow", mtow) && mtow > 0.0) {
        res.hasWingLoading = true;
        res.wingLoadingN = (mtow * kGravity) / res.area;
        res.wingLoadingGdm2 = (mtow * 1000.0) / (res.area * 100.0);
    }

    res.valid = true;
    return res;
}

CalculationSummary SpreadsheetModel::CalculateAndCheck() {
    ClearAllMismatches();
    CalculationSummary summary;

    bool changed = true;
    for (int pass = 0; pass < 5 && changed; ++pass) {
        changed = false;

        auto checkOrFill = [&](const std::wstring& areaId, const std::wstring& measureId, double expectedVal) {
            if (!std::isfinite(expectedVal)) return;
            int a = 0, r = 0;
            if (!FindMeasureIndices(areaId, measureId, a, r)) return;
            CadMeasure& m = areas_[a].measures[r];

            if (!m.hasValue) {
                m.hasValue = true;
                m.value = expectedVal;
                m.hasMismatch = false;
                m.calculatedValue = 0.0;
                summary.autoFilledChanges.push_back({a, r, false, 0.0, true, expectedVal});
                ++summary.filledCount;
                changed = true;
            } else if (!ValuesMatch(m.value, expectedVal)) {
                m.hasMismatch = true;
                m.calculatedValue = expectedVal;
            } else {
                m.hasMismatch = false;
                m.calculatedValue = 0.0;
            }
        };

        // 1. Wing <-> General shared inputs
        double v = 0.0;
        if (GetMeasureById(L"asa", L"envergadura", v)) {
            checkOrFill(L"geral", L"envergadura", v);
        } else if (GetMeasureById(L"geral", L"envergadura", v)) {
            checkOrFill(L"asa", L"envergadura", v);
        }

        if (GetMeasureById(L"asa", L"corda_raiz", v)) {
            checkOrFill(L"geral", L"corda_raiz", v);
        } else if (GetMeasureById(L"geral", L"corda_raiz", v)) {
            checkOrFill(L"asa", L"corda_raiz", v);
        }

        if (GetMeasureById(L"asa", L"corda_ponta", v)) {
            checkOrFill(L"geral", L"corda_ponta", v);
        } else if (GetMeasureById(L"geral", L"corda_ponta", v)) {
            checkOrFill(L"asa", L"corda_ponta", v);
        }

        if (GetMeasureById(L"asa", L"incidencia", v)) {
            checkOrFill(L"aerodinamica", L"incidencia_asa", v);
        } else if (GetMeasureById(L"aerodinamica", L"incidencia_asa", v)) {
            checkOrFill(L"asa", L"incidencia", v);
        }

        // 2. Wing derived geometry -> General & Aerodynamics
        WingGeometryResult wing = ComputeWingGeometry();
        if (wing.valid) {
            checkOrFill(L"geral", L"area_alar", wing.area);
            checkOrFill(L"geral", L"cma", wing.mac);
            checkOrFill(L"geral", L"alongamento", wing.aspectRatio);
            checkOrFill(L"aerodinamica", L"oswald", wing.oswaldE);
        }

        // 3. General masses: MTOW = Massa Vazia + Carga Paga
        double mVazia = 0.0, mCarga = 0.0, mtow = 0.0;
        bool hasVazia = GetMeasureById(L"geral", L"massa_vazia", mVazia);
        bool hasCarga = GetMeasureById(L"geral", L"carga_paga", mCarga);
        bool hasMtow = GetMeasureById(L"geral", L"mtow", mtow);

        if (hasVazia && hasCarga) {
            checkOrFill(L"geral", L"mtow", mVazia + mCarga);
        } else if (hasMtow && hasVazia && !hasCarga && mtow >= mVazia) {
            checkOrFill(L"geral", L"carga_paga", mtow - mVazia);
        } else if (hasMtow && hasCarga && !hasVazia && mtow >= mCarga) {
            checkOrFill(L"geral", L"massa_vazia", mtow - mCarga);
        }

        // Gather common parameters for Aerodynamics / Loads / Propulsion / Stability
        double b = 0.0, S = 0.0, cma = 0.0, AR = 0.0;
        bool hasB = GetMeasureById(L"geral", L"envergadura", b) && b > 0.0;
        bool hasS = GetMeasureById(L"geral", L"area_alar", S) && S > 0.0;
        bool hasCma = GetMeasureById(L"geral", L"cma", cma) && cma > 0.0;
        bool hasAR = GetMeasureById(L"geral", L"alongamento", AR) && AR > 0.0;
        hasMtow = GetMeasureById(L"geral", L"mtow", mtow) && mtow > 0.0;

        // 4. Aerodynamics
        double clMax = 0.0, vCruise = 0.0, cd0 = 0.0, oswald = 0.0;
        if (hasMtow && hasS && GetMeasureById(L"aerodinamica", L"cl_max", clMax) && clMax > 0.0) {
            double vStall = std::sqrt((2.0 * mtow * kGravity) / (kAirDensity * S * clMax));
            checkOrFill(L"aerodinamica", L"v_estol", vStall);
        }
        if (hasMtow && hasS && GetMeasureById(L"aerodinamica", L"v_cruzeiro", vCruise) && vCruise > 0.0) {
            double clCruise = (2.0 * mtow * kGravity) / (kAirDensity * vCruise * vCruise * S);
            checkOrFill(L"aerodinamica", L"cl_cruzeiro", clCruise);
        }
        if (hasCma && GetMeasureById(L"aerodinamica", L"v_cruzeiro", vCruise) && vCruise > 0.0) {
            double re = (vCruise * cma) / kKinematicViscosity;
            checkOrFill(L"aerodinamica", L"reynolds", re);
        }
        if (hasAR &&
            GetMeasureById(L"aerodinamica", L"cd0", cd0) && cd0 > 0.0 &&
            GetMeasureById(L"aerodinamica", L"oswald", oswald) && oswald > 0.0) {
            double kInd = 1.0 / (kPi * AR * oswald);
            double ldMax = 1.0 / (2.0 * std::sqrt(cd0 * kInd));
            checkOrFill(L"aerodinamica", L"razao_ld_max", ldMax);
        }

        // 5. Loads
        if (hasMtow && hasS) {
            checkOrFill(L"cargas", L"carga_alar", (mtow * kGravity) / S);
        }
        double nPos = 0.0;
        if (hasMtow && GetMeasureById(L"cargas", L"fator_carga_pos", nPos) && nPos > 0.0) {
            checkOrFill(L"cargas", L"sustentacao_max", nPos * mtow * kGravity);
        }
        double lMax = 0.0;
        if (GetMeasureById(L"cargas", L"sustentacao_max", lMax) && lMax > 0.0) {
            checkOrFill(L"cargas", L"cortante_raiz", lMax * 0.5);
            if (hasB) {
                // Elliptic spanwise lift distribution root bending moment
                checkOrFill(L"cargas", L"momento_fletor_raiz", (lMax * b) / (3.0 * kPi));
            }
        }

        // 6. Propulsion
        double thrust = 0.0, battV = 0.0, maxI = 0.0;
        if (hasMtow && GetMeasureById(L"propulsao", L"empuxo_estatico", thrust) && thrust > 0.0) {
            checkOrFill(L"propulsao", L"relacao_tw", thrust / (mtow * kGravity));
        }
        if (GetMeasureById(L"propulsao", L"tensao_bateria", battV) && battV > 0.0 &&
            GetMeasureById(L"propulsao", L"corrente_max", maxI) && maxI > 0.0) {
            checkOrFill(L"propulsao", L"potencia_motor", battV * maxI);
        }

        // 7. Stability
        double sEh = 0.0, lEh = 0.0, sEv = 0.0, lEv = 0.0;
        if (hasS && hasCma &&
            GetMeasureById(L"estabilidade", L"area_eh", sEh) && sEh > 0.0 &&
            GetMeasureById(L"estabilidade", L"braco_eh", lEh) && lEh > 0.0) {
            checkOrFill(L"estabilidade", L"volume_cauda_h", (sEh * lEh) / (S * cma));
        }
        if (hasS && hasB &&
            GetMeasureById(L"estabilidade", L"area_ev", sEv) && sEv > 0.0 &&
            GetMeasureById(L"estabilidade", L"braco_ev", lEv) && lEv > 0.0) {
            checkOrFill(L"estabilidade", L"volume_cauda_v", (sEv * lEv) / (S * b));
        }
    }

    summary.mismatchCount = TotalMismatchCount();
    return summary;
}

bool SpreadsheetModel::HasMismatch(int areaIndex, int row) const {
    if (areaIndex < 0 || areaIndex >= static_cast<int>(areas_.size())) return false;
    const auto& measures = areas_[areaIndex].measures;
    if (row < 0 || row >= static_cast<int>(measures.size())) return false;
    return measures[row].hasMismatch;
}

bool SpreadsheetModel::GetMismatchExpected(int areaIndex, int row, double& outExpected) const {
    if (!HasMismatch(areaIndex, row)) return false;
    outExpected = areas_[areaIndex].measures[row].calculatedValue;
    return true;
}

int SpreadsheetModel::MismatchCountInArea(int areaIndex) const {
    if (areaIndex < 0 || areaIndex >= static_cast<int>(areas_.size())) return 0;
    int count = 0;
    for (const auto& m : areas_[areaIndex].measures) {
        if (m.hasMismatch) ++count;
    }
    return count;
}

int SpreadsheetModel::TotalMismatchCount() const {
    int count = 0;
    for (int a = 0; a < static_cast<int>(areas_.size()); ++a) {
        count += MismatchCountInArea(a);
    }
    return count;
}

void SpreadsheetModel::ClearAllMismatches() {
    for (auto& area : areas_) {
        for (auto& m : area.measures) {
            m.hasMismatch = false;
            m.calculatedValue = 0.0;
        }
    }
}

bool SpreadsheetModel::ApplySingleMismatch(int areaIndex, int row, CalculationChange& outChange) {
    if (!HasMismatch(areaIndex, row)) return false;
    CadMeasure& m = areas_[areaIndex].measures[row];
    outChange = {areaIndex, row, m.hasValue, m.value, true, m.calculatedValue};
    m.hasValue = true;
    m.value = m.calculatedValue;
    m.hasMismatch = false;
    m.calculatedValue = 0.0;
    return true;
}

std::vector<CalculationChange> SpreadsheetModel::ApplyAllMismatches() {
    std::vector<CalculationChange> changes;
    for (int a = 0; a < static_cast<int>(areas_.size()); ++a) {
        for (int r = 0; r < static_cast<int>(areas_[a].measures.size()); ++r) {
            CalculationChange ch;
            if (ApplySingleMismatch(a, r, ch)) {
                changes.push_back(ch);
            }
        }
    }
    return changes;
}

CellDisplay SpreadsheetModel::GetDisplay(int row, int col) const {
    CellDisplay disp;
    if (!IsValidCell(row, col)) return disp;

    const CadMeasure& m = areas_[activeArea_].measures[row];
    if (col == kColMeasure) {
        disp.text = m.label;
        disp.isFixed = true;
        return disp;
    }

    if (m.hasValue) {
        disp.isNumeric = true;
        disp.numericValue = m.value;
        disp.text = FormatDouble(m.value);
    }
    disp.hasMismatch = m.hasMismatch;
    disp.expectedValue = m.calculatedValue;
    return disp;
}

int SpreadsheetModel::GetColWidth(int col) const {
    if (col < 0 || col >= kColCount) return 150;
    return areas_[activeArea_].colWidths[col];
}

void SpreadsheetModel::SetColWidth(int col, int width) {
    if (col < 0 || col >= kColCount) return;
    areas_[activeArea_].colWidths[col] = std::clamp(width, kMinColWidth, kMaxColWidth);
}

int SpreadsheetModel::GetRowHeight(int row) const {
    const auto& heights = areas_[activeArea_].rowHeights;
    if (row < 0 || row >= static_cast<int>(heights.size())) return kDefaultRowHeight;
    return heights[row];
}

void SpreadsheetModel::SetRowHeight(int row, int height) {
    auto& heights = areas_[activeArea_].rowHeights;
    if (row < 0 || row >= static_cast<int>(heights.size())) return;
    heights[row] = std::clamp(height, kMinRowHeight, kMaxRowHeight);
}

int SpreadsheetModel::FilledCountInActiveArea() const {
    int count = 0;
    for (const auto& m : areas_[activeArea_].measures) {
        if (m.hasValue) ++count;
    }
    return count;
}

RangeStats SpreadsheetModel::ComputeStats(const CellRange& range) const {
    RangeStats stats;
    CellRange norm = range.Normalized();
    for (int r = norm.startRow; r <= norm.endRow; ++r) {
        for (int c = norm.startCol; c <= norm.endCol; ++c) {
            if (!IsValidCell(r, c)) continue;
            CellDisplay disp = GetDisplay(r, c);
            if (!disp.text.empty()) {
                ++stats.count;
            }
            if (disp.isNumeric) {
                ++stats.numericCount;
                stats.sum += disp.numericValue;
            }
        }
    }
    if (stats.numericCount > 0) {
        stats.average = stats.sum / static_cast<double>(stats.numericCount);
    }
    return stats;
}

void SpreadsheetModel::ClearActiveAreaValues() {
    for (auto& m : areas_[activeArea_].measures) {
        m.hasValue = false;
        m.value = 0.0;
        m.hasMismatch = false;
        m.calculatedValue = 0.0;
    }
}

void SpreadsheetModel::ClearAllValues() {
    for (auto& area : areas_) {
        for (auto& m : area.measures) {
            m.hasValue = false;
            m.value = 0.0;
            m.hasMismatch = false;
            m.calculatedValue = 0.0;
        }
    }
}

void SpreadsheetModel::PopulateSampleValues() {
    ClearAllValues();

    // Asa
    SetMeasureById(L"asa", L"envergadura", true, 2.10);
    SetMeasureById(L"asa", L"corda_raiz", true, 0.34);
    SetMeasureById(L"asa", L"corda_ponta", true, 0.22);
    SetMeasureById(L"asa", L"enflechamento_le", true, 4.5);
    SetMeasureById(L"asa", L"diedro", true, 3.0);
    SetMeasureById(L"asa", L"incidencia", true, 2.0);
    SetMeasureById(L"asa", L"torcao", true, -1.5);
    SetMeasureById(L"asa", L"espessura_tc", true, 12.0);

    // Geral (only primary inputs; leave derived fields ready for "Calcular" or put one mismatch to demonstrate!)
    SetMeasureById(L"geral", L"comp_fuselagem", true, 1.35);
    SetMeasureById(L"geral", L"massa_vazia", true, 2.45);
    SetMeasureById(L"geral", L"carga_paga", true, 7.55);
    SetMeasureById(L"geral", L"pos_cg", true, 28.5);

    // Aerodinâmica
    SetMeasureById(L"aerodinamica", L"cl_max", true, 1.62);
    SetMeasureById(L"aerodinamica", L"cd0", true, 0.038);
    SetMeasureById(L"aerodinamica", L"v_cruzeiro", true, 20.5);
    SetMeasureById(L"aerodinamica", L"angulo_estol", true, 14.0);

    // Cargas
    SetMeasureById(L"cargas", L"fator_carga_pos", true, 3.5);
    SetMeasureById(L"cargas", L"fator_carga_neg", true, -1.5);
    SetMeasureById(L"cargas", L"fator_seguranca", true, 1.5);
    SetMeasureById(L"cargas", L"carga_trem_pouso", true, 294.3);
    SetMeasureById(L"cargas", L"torque_torcao_asa", true, 18.4);

    // Propulsão
    SetMeasureById(L"propulsao", L"empuxo_estatico", true, 42.5);
    SetMeasureById(L"propulsao", L"rpm_max", true, 10800.0);
    SetMeasureById(L"propulsao", L"diametro_helice", true, 15.0);
    SetMeasureById(L"propulsao", L"passo_helice", true, 8.0);
    SetMeasureById(L"propulsao", L"tensao_bateria", true, 22.2);
    SetMeasureById(L"propulsao", L"capacidade_bateria", true, 3300.0);
    SetMeasureById(L"propulsao", L"corrente_max", true, 52.0);

    // Estabilidade
    SetMeasureById(L"estabilidade", L"area_eh", true, 0.118);
    SetMeasureById(L"estabilidade", L"braco_eh", true, 0.78);
    SetMeasureById(L"estabilidade", L"area_ev", true, 0.062);
    SetMeasureById(L"estabilidade", L"braco_ev", true, 0.76);
    SetMeasureById(L"estabilidade", L"margem_estatica", true, 11.5);
    SetMeasureById(L"estabilidade", L"deflexao_profundor", true, 22.0);
    SetMeasureById(L"estabilidade", L"deflexao_aileron", true, 20.0);
    SetMeasureById(L"estabilidade", L"deflexao_leme", true, 25.0);
}

std::wstring SpreadsheetModel::ExportTSV(const CellRange& range) const {
    CellRange norm = range.Normalized();
    std::wstring out;
    for (int r = norm.startRow; r <= norm.endRow; ++r) {
        if (r > norm.startRow) out += L"\r\n";
        for (int c = norm.startCol; c <= norm.endCol; ++c) {
            if (c > norm.startCol) out += L'\t';
            out += GetRaw(r, c);
        }
    }
    return out;
}

bool SpreadsheetModel::SaveCSV(const std::wstring& filePath) const {
    std::ofstream out(filePath, std::ios::binary);
    if (!out.is_open()) return false;

    const unsigned char bom[] = {0xEF, 0xBB, 0xBF};
    out.write(reinterpret_cast<const char*>(bom), sizeof(bom));

    auto escapeCsv = [](const std::wstring& val) -> std::wstring {
        if (val.find_first_of(L",\"\r\n") == std::wstring::npos) return val;
        std::wstring res = L"\"";
        for (wchar_t ch : val) {
            if (ch == L'"') res.push_back(L'"');
            res.push_back(ch);
        }
        res.push_back(L'"');
        return res;
    };

    std::string headerUtf8 = WideToUtf8(L"Area,Medida,Valor\r\n");
    out.write(headerUtf8.data(), static_cast<std::streamsize>(headerUtf8.size()));

    for (const auto& area : areas_) {
        for (const auto& m : area.measures) {
            std::wstring valStr = m.hasValue ? FormatDouble(m.value) : L"";
            std::wstring line = escapeCsv(area.name) + L"," + escapeCsv(m.label) + L"," + escapeCsv(valStr) + L"\r\n";
            std::string utf8 = WideToUtf8(line);
            out.write(utf8.data(), static_cast<std::streamsize>(utf8.size()));
        }
    }
    return out.good();
}

bool SpreadsheetModel::LoadCSV(const std::wstring& filePath) {
    std::ifstream in(filePath, std::ios::binary);
    if (!in.is_open()) return false;

    std::string bytes((std::istreambuf_iterator<char>(in)), std::istreambuf_iterator<char>());
    if (bytes.size() >= 3 &&
        static_cast<unsigned char>(bytes[0]) == 0xEF &&
        static_cast<unsigned char>(bytes[1]) == 0xBB &&
        static_cast<unsigned char>(bytes[2]) == 0xBF) {
        bytes.erase(0, 3);
    }

    std::wstring content = Utf8ToWide(bytes);
    if (content.empty() && !bytes.empty()) {
        int sz = MultiByteToWideChar(CP_ACP, 0, bytes.data(), static_cast<int>(bytes.size()), nullptr, 0);
        if (sz > 0) {
            content.resize(sz);
            MultiByteToWideChar(CP_ACP, 0, bytes.data(), static_cast<int>(bytes.size()), &content[0], sz);
        }
    }

    std::vector<std::vector<std::wstring>> rows;
    std::vector<std::wstring> currentRow;
    std::wstring field;
    bool inQuotes = false;

    for (size_t i = 0; i < content.size(); ++i) {
        wchar_t ch = content[i];
        if (inQuotes) {
            if (ch == L'"') {
                if (i + 1 < content.size() && content[i + 1] == L'"') {
                    field.push_back(L'"');
                    ++i;
                } else {
                    inQuotes = false;
                }
            } else {
                field.push_back(ch);
            }
        } else {
            if (ch == L'"') {
                inQuotes = true;
            } else if (ch == L',') {
                currentRow.push_back(field);
                field.clear();
            } else if (ch == L'\r') {
                continue;
            } else if (ch == L'\n') {
                currentRow.push_back(field);
                field.clear();
                rows.push_back(std::move(currentRow));
                currentRow.clear();
            } else {
                field.push_back(ch);
            }
        }
    }
    if (!field.empty() || !currentRow.empty()) {
        currentRow.push_back(field);
        rows.push_back(std::move(currentRow));
    }

    if (rows.empty()) return false;

    ClearAllValues();

    for (size_t i = 0; i < rows.size(); ++i) {
        const auto& cols = rows[i];
        if (cols.size() >= 3) {
            if (i == 0 && Trim(cols[0]) == L"Area" && Trim(cols[1]) == L"Medida") continue;
            const std::wstring areaName = Trim(cols[0]);
            const std::wstring measureLabel = Trim(cols[1]);
            const std::wstring valStr = Trim(cols[2]);

            double parsed = 0.0;
            if (valStr.empty() || !TryParseDouble(valStr, parsed)) continue;

            for (auto& area : areas_) {
                if (area.name == areaName || area.id == areaName) {
                    for (auto& m : area.measures) {
                        if (m.label == measureLabel || m.id == measureLabel) {
                            m.hasValue = true;
                            m.value = parsed;
                            break;
                        }
                    }
                    break;
                }
            }
        } else if (cols.size() == 2) {
            const std::wstring measureLabel = Trim(cols[0]);
            const std::wstring valStr = Trim(cols[1]);
            double parsed = 0.0;
            if (valStr.empty() || !TryParseDouble(valStr, parsed)) continue;
            for (auto& m : areas_[activeArea_].measures) {
                if (m.label == measureLabel || m.id == measureLabel) {
                    m.hasValue = true;
                    m.value = parsed;
                    break;
                }
            }
        }
    }

    return true;
}

bool SpreadsheetModel::TryParseDouble(const std::wstring& text, double& outValue) {
    std::wstring trimmed = Trim(text);
    if (trimmed.empty()) return false;

    std::wstring normalized;
    normalized.reserve(trimmed.size());
    int commaCount = 0;
    int dotCount = 0;
    for (wchar_t ch : trimmed) {
        if (ch == L',') {
            ++commaCount;
            normalized.push_back(L'.');
        } else if (ch == L'.') {
            ++dotCount;
            normalized.push_back(L'.');
        } else if (iswspace(ch)) {
            return false;
        } else {
            normalized.push_back(ch);
        }
    }
    if (commaCount > 0 && dotCount > 0) return false;

    wchar_t* endPtr = nullptr;
    double val = std::wcstod(normalized.c_str(), &endPtr);
    if (endPtr == normalized.c_str() || *endPtr != L'\0' || !std::isfinite(val)) {
        return false;
    }
    outValue = val;
    return true;
}

std::wstring SpreadsheetModel::FormatDouble(double value) {
    if (std::abs(value) < 1e-12) {
        value = 0.0;
    }
    std::wostringstream oss;
    oss.precision(10);
    oss << value;
    return oss.str();
}

std::wstring SpreadsheetModel::ColToName(int col) {
    if (col < 0) return L"";
    std::wstring name;
    int c = col;
    while (c >= 0) {
        name.insert(name.begin(), static_cast<wchar_t>(L'A' + (c % 26)));
        c = (c / 26) - 1;
    }
    return name;
}

bool SpreadsheetModel::ParseCellRef(const std::wstring& ref, int& outRow, int& outCol) {
    std::wstring clean;
    clean.reserve(ref.size());
    for (wchar_t ch : ref) {
        if (ch != L'$') clean.push_back(ch);
    }
    if (clean.size() < 2) return false;

    size_t i = 0;
    int col = 0;
    while (i < clean.size() && iswalpha(clean[i])) {
        wchar_t up = static_cast<wchar_t>(towupper(clean[i]));
        if (up < L'A' || up > L'Z') return false;
        col = col * 26 + (up - L'A' + 1);
        ++i;
    }
    if (i == 0 || i >= clean.size()) return false;

    int row = 0;
    while (i < clean.size()) {
        if (!iswdigit(clean[i])) return false;
        row = row * 10 + (clean[i] - L'0');
        ++i;
    }
    if (row <= 0) return false;

    outCol = col - 1;
    outRow = row - 1;
    return true;
}

std::wstring SpreadsheetModel::FormatCoord(int row, int col) {
    return ColToName(col) + std::to_wstring(row + 1);
}

std::wstring SpreadsheetModel::FormatRange(const CellRange& range) {
    CellRange norm = range.Normalized();
    if (norm.startRow == norm.endRow && norm.startCol == norm.endCol) {
        return FormatCoord(norm.startRow, norm.startCol);
    }
    return FormatCoord(norm.startRow, norm.startCol) + L":" + FormatCoord(norm.endRow, norm.endCol);
}
