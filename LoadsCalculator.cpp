#include "LoadsCalculator.h"

#include <algorithm>
#include <cmath>
#include <sstream>

namespace {

constexpr double kPi = 3.14159265358979323846;
constexpr double kGravity = 9.80665;
constexpr double kAirDensity = 1.225;

} // namespace

LoadsChartsData ComputeLoadsCharts(const SpreadsheetModel& model) {
    LoadsChartsData out;

    double b = 0.0, cr = 0.0, ct = 0.0;
    if (!model.GetMeasureById(L"asa", L"envergadura", b)) {
        model.GetMeasureById(L"geral", L"envergadura", b);
    }
    if (!model.GetMeasureById(L"asa", L"corda_raiz", cr)) {
        model.GetMeasureById(L"geral", L"corda_raiz", cr);
    }
    if (!model.GetMeasureById(L"asa", L"corda_ponta", ct)) {
        model.GetMeasureById(L"geral", L"corda_ponta", ct);
    }

    double S = 0.0;
    if (!model.GetMeasureById(L"geral", L"area_alar", S) && b > 0.0 && cr > 0.0 && ct >= 0.0) {
        S = 0.5 * b * (cr + ct);
    }

    double mtow = 0.0;
    if (!model.GetMeasureById(L"geral", L"mtow", mtow) || mtow <= 0.0) {
        double mVazia = 0.0, mCarga = 0.0;
        bool hasV = model.GetMeasureById(L"geral", L"massa_vazia", mVazia);
        bool hasC = model.GetMeasureById(L"geral", L"carga_paga", mCarga);
        if (hasV && hasC) mtow = mVazia + mCarga;
        else if (hasV) mtow = mVazia;
    }

    if (b <= 0.0 || cr <= 0.0 || ct < 0.0 || S <= 0.0) {
        out.statusNote = L"Informe Envergadura, Corda da Raiz e Corda da Ponta (> 0) na aba 'Asa'.";
        return out;
    }
    if (mtow <= 0.0) {
        out.statusNote = L"Informe MTOW (ou Massa Vazia + Carga Paga) na aba 'Geral' para calcular cargas.";
        return out;
    }

    std::vector<std::wstring> defaultsUsed;

    double clMax = 1.5;
    if (!model.GetMeasureById(L"aerodinamica", L"cl_max", clMax) || clMax <= 0.0) {
        clMax = 1.5;
        defaultsUsed.push_back(L"CLmax=1.5");
    }

    double nPos = 3.5;
    if (!model.GetMeasureById(L"cargas", L"fator_carga_pos", nPos) || nPos <= 0.0) {
        nPos = 3.5;
        defaultsUsed.push_back(L"+n=3.5");
    }

    double nNeg = -1.5;
    if (!model.GetMeasureById(L"cargas", L"fator_carga_neg", nNeg) || nNeg >= 0.0) {
        if (nNeg > 0.0) nNeg = -nNeg;
        else {
            nNeg = -1.5;
            defaultsUsed.push_back(L"-n=-1.5");
        }
    }

    double fs = 1.5;
    if (!model.GetMeasureById(L"cargas", L"fator_seguranca", fs) || fs < 1.0) {
        fs = 1.5;
        defaultsUsed.push_back(L"FS=1.5");
    }

    double W = mtow * kGravity;
    double vStall = std::sqrt((2.0 * W) / (kAirDensity * S * clMax));
    double vManeuver = vStall * std::sqrt(nPos);

    double vCruise = 0.0;
    if (!model.GetMeasureById(L"aerodinamica", L"v_cruzeiro", vCruise) || vCruise <= 0.0) {
        vCruise = std::max(vStall * 1.45, vManeuver * 0.85);
        defaultsUsed.push_back(L"Vc estimado");
    }
    double vDive = std::max(1.35 * vCruise, 1.15 * vManeuver);

    out.wingspan = b;
    out.area = S;
    out.mtowKg = mtow;
    out.weightN = W;
    out.clMax = clMax;
    out.vStall = vStall;
    out.vManeuver = vManeuver;
    out.vCruise = vCruise;
    out.vDive = vDive;
    out.nPos = nPos;
    out.nNeg = nNeg;
    out.safetyFactor = fs;

    // -------------------------------------------------------------------------
    // 1. V-n Diagram
    // -------------------------------------------------------------------------
    double clMin = -0.65 * clMax;
    double vStallNeg = std::sqrt((2.0 * W) / (kAirDensity * S * std::abs(clMin)));
    double vManeuverNeg = vStallNeg * std::sqrt(std::abs(nNeg));

    constexpr int kVnSteps = 80;
    for (int i = 0; i <= kVnSteps; ++i) {
        double v = vDive * static_cast<double>(i) / kVnSteps;
        double nUp = std::min(nPos, (v / vStall) * (v / vStall));
        out.vnLimitUpper.push_back({v, nUp});
        out.vnUltUpper.push_back({v, nUp * fs});
    }
    // Close limit envelope vertically at V_D down to 0
    out.vnLimitUpper.push_back({vDive, 0.0});
    out.vnUltUpper.push_back({vDive, 0.0});

    for (int i = 0; i <= kVnSteps; ++i) {
        double v = vDive * static_cast<double>(i) / kVnSteps;
        double nLow = 0.0;
        if (v <= vManeuverNeg) {
            nLow = std::max(nNeg, -((v / vStallNeg) * (v / vStallNeg)));
        } else if (v <= vCruise || vCruise >= vDive) {
            nLow = nNeg;
        } else {
            double t = (v - vCruise) / (vDive - vCruise);
            nLow = nNeg * (1.0 - t);
        }
        out.vnLimitLower.push_back({v, nLow});
        out.vnUltLower.push_back({v, nLow * fs});
    }

    // -------------------------------------------------------------------------
    // 2. Schrenk Lift Distribution along semi-span y in [0, b/2]
    // -------------------------------------------------------------------------
    constexpr int kSpanSteps = 100;
    double halfSpan = 0.5 * b;
    double dy = halfSpan / kSpanSteps;
    double totalLift = nPos * W;

    out.liftSchrenk.resize(kSpanSteps + 1);
    out.liftElliptic.resize(kSpanSteps + 1);

    for (int i = 0; i <= kSpanSteps; ++i) {
        double y = dy * i;
        double eta = std::min(1.0, y / halfSpan);
        double cLocal = cr + (ct - cr) * eta;
        double cEll = (4.0 * S / (kPi * b)) * std::sqrt(std::max(0.0, 1.0 - eta * eta));
        double cSchrenk = 0.5 * (cLocal + cEll);

        double lSchrenk = (totalLift / S) * cSchrenk;
        double lEll = (totalLift / S) * cEll;

        out.liftSchrenk[i] = {y, lSchrenk};
        out.liftElliptic[i] = {y, lEll};
        out.maxLiftPerMeter = std::max(out.maxLiftPerMeter, std::max(lSchrenk, lEll));
    }

    // -------------------------------------------------------------------------
    // 3. Shear Force V(y) & 4. Bending Moment M(y) integrated tip -> root
    // -------------------------------------------------------------------------
    out.shearForce.resize(kSpanSteps + 1);
    out.bendingMomentLimit.resize(kSpanSteps + 1);
    out.bendingMomentUlt.resize(kSpanSteps + 1);

    out.shearForce[kSpanSteps] = {halfSpan, 0.0};
    for (int i = kSpanSteps - 1; i >= 0; --i) {
        double y = dy * i;
        double avgLift = 0.5 * (out.liftSchrenk[i].y + out.liftSchrenk[i + 1].y);
        out.shearForce[i] = {y, out.shearForce[i + 1].y + avgLift * dy};
    }

    out.bendingMomentLimit[kSpanSteps] = {halfSpan, 0.0};
    out.bendingMomentUlt[kSpanSteps] = {halfSpan, 0.0};
    for (int i = kSpanSteps - 1; i >= 0; --i) {
        double y = dy * i;
        double avgShear = 0.5 * (out.shearForce[i].y + out.shearForce[i + 1].y);
        double mLim = out.bendingMomentLimit[i + 1].y + avgShear * dy;
        out.bendingMomentLimit[i] = {y, mLim};
        out.bendingMomentUlt[i] = {y, mLim * fs};
    }

    out.rootShearN = out.shearForce[0].y;
    out.rootMomentNm = out.bendingMomentLimit[0].y;
    out.ultRootMomentNm = out.bendingMomentUlt[0].y;
    out.valid = true;

    if (!defaultsUsed.empty()) {
        std::wostringstream oss;
        oss << L"Padrões usados onde vazio: ";
        for (size_t i = 0; i < defaultsUsed.size(); ++i) {
            if (i > 0) oss << L", ";
            oss << defaultsUsed[i];
        }
        out.statusNote = oss.str();
    } else {
        out.statusNote = L"Calculado com os parâmetros completos da tabela.";
    }

    return out;
}

