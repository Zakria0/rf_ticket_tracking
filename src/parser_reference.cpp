#include "parser_reference.h"
#include "config.h"
#include <OpenXLSX.hpp>
#include <algorithm>
#include <cctype>
#include <iostream>
#include <stdexcept>

ReferenceData ReferenceParser::parseFile(const std::string& filePath) {
    ReferenceData ref;

    OpenXLSX::XLDocument doc;
    doc.open(filePath);
    auto wb = doc.workbook();

    auto sheet = wb.worksheet("Data");
    int rowCount = static_cast<int>(sheet.rowCount());

    if (rowCount < 2) {
        doc.close();
        throw std::runtime_error("Data sheet has insufficient rows");
    }

    auto isOui = [](const std::string& s) -> bool {
        std::string lower = s;
        std::transform(lower.begin(), lower.end(), lower.begin(),
                       [](unsigned char c) { return std::tolower(c); });
        return lower == "oui" || lower == "yes" || lower == "true" || lower == "1";
    };

    std::string prevEdsHeader;
    for (int row = 1; row <= rowCount; ++row) {
        std::string colD = trim(readCellAsString(sheet, row, 4));
        std::string colE = trim(readCellAsString(sheet, row, 5));
        std::string colG = trim(readCellAsString(sheet, row, 7));
        std::string colH = trim(readCellAsString(sheet, row, 8));
        std::string colM = trim(readCellAsString(sheet, row, 13));
        std::string colN = trim(readCellAsString(sheet, row, 14));

        if (row == 1) continue;

        if (!colD.empty() && !colE.empty()) {
            std::string lowerE = colE;
            std::transform(lowerE.begin(), lowerE.end(), lowerE.begin(),
                           [](unsigned char c) { return std::tolower(c); });
            if (lowerE == "vip") {
                ref.vipSites.insert(colD);
            }
        }

        if (!colG.empty() && isOui(colH)) {
            ref.planEteSites.insert(colG);
        }

        if (!colM.empty() && !colN.empty()) {
            int edsId = -1;
            try { edsId = std::stoi(colM); } catch (...) { edsId = -1; }
            if (edsId > 0) {
                std::string lower = colN;
                std::transform(lower.begin(), lower.end(), lower.begin(),
                               [](unsigned char c) { return std::tolower(c); });
                if (lower == "btscom") ref.edsToProvider[edsId] = Provider::BTScom;
                else if (lower == "nomatis") ref.edsToProvider[edsId] = Provider::Nomatis;
                else if (lower == "circet") ref.edsToProvider[edsId] = Provider::Circet;
                else if (lower == "tmc-radio" || lower == "tmcradio") ref.edsToProvider[edsId] = Provider::TMCRadio;
            }
        }
    }

    doc.close();

    std::cout << "Reference loaded: " << ref.vipSites.size() << " VIP sites, "
              << ref.planEteSites.size() << " Plan d'ete sites, "
              << ref.edsToProvider.size() << " EDS mappings\n";
    return ref;
}

std::string ReferenceParser::readCellAsString(OpenXLSX::XLWorksheet& sheet, int row, int col) {
    if (col < 1) return "";
    try {
        auto cell = sheet.cell(row, col);
        auto& v = cell.value();
        switch (v.type()) {
            case OpenXLSX::XLValueType::String: return v.get<std::string>();
            case OpenXLSX::XLValueType::Integer: return std::to_string(v.get<int64_t>());
            case OpenXLSX::XLValueType::Float: return std::to_string(v.get<double>());
            case OpenXLSX::XLValueType::Boolean: return v.get<bool>() ? "true" : "false";
            default: return "";
        }
    } catch (...) {
        return "";
    }
}

int ReferenceParser::readCellAsInt(OpenXLSX::XLWorksheet& sheet, int row, int col) {
    if (col < 1) return -1;
    try {
        auto cell = sheet.cell(row, col);
        auto& v = cell.value();
        switch (v.type()) {
            case OpenXLSX::XLValueType::Integer: return static_cast<int>(v.get<int64_t>());
            case OpenXLSX::XLValueType::Float: return static_cast<int>(v.get<double>());
            default: return -1;
        }
    } catch (...) {
        return -1;
    }
}

std::string ReferenceParser::trim(const std::string& str) {
    auto start = std::find_if_not(str.begin(), str.end(), [](unsigned char c) { return std::isspace(c); });
    auto end = std::find_if_not(str.rbegin(), str.rend(), [](unsigned char c) { return std::isspace(c); }).base();
    return (start < end) ? std::string(start, end) : std::string();
}
