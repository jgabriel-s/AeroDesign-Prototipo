#pragma once

#include <string>
#include <vector>

#include "SpreadsheetModel.h"

struct Point2D {
    double x = 0.0;
    double y = 0.0;
};

struct LoadsChartsData {
    bool valid = false;
    std::wstring statusNote;

    // Input summary
    double wingspan = 0.0;
    double area = 0.0;
    double mtowKg = 0.0;
    double weightN = 0.0;
    double clMax = 1.5;
    double vStall = 0.0;
    double vManeuver = 0.0;
    double vCruise = 0.0;
    double vDive = 0.0;
    double nPos = 3.5;
    double nNeg = -1.5;
    double safetyFactor = 1.5;

    // Peak outputs
    double maxLiftPerMeter = 0.0;
    double rootShearN = 0.0;
    double rootMomentNm = 0.0;
    double ultRootMomentNm = 0.0;

    // 1. V-n Diagram
    std::vector<Point2D> vnLimitUpper;
    std::vector<Point2D> vnLimitLower;
    std::vector<Point2D> vnUltUpper;
    std::vector<Point2D> vnUltLower;

    // 2. Lift Distribution (semi-span y in [0, b/2])
    std::vector<Point2D> liftSchrenk;
    std::vector<Point2D> liftElliptic;

    // 3. Shear Force V(y)
    std::vector<Point2D> shearForce;

    // 4. Bending Moment M(y)
    std::vector<Point2D> bendingMomentLimit;
    std::vector<Point2D> bendingMomentUlt;
};

LoadsChartsData ComputeLoadsCharts(const SpreadsheetModel& model);

