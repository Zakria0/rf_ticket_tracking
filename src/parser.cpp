#include "parser.h"
#include <OpenXLSX.hpp>
#include <algorithm>
#include <cctype>
#include <iostream>
#include <stdexcept>

ExcelParser::ExcelParser(const ColumnMapping& mapping)
    : m_mapping(mapping) {}

ParsedData ExcelParser::loadFile(const std::string& filePath,
                                  const std::string& ticketSheetName,
                                  const std::string& teamLookupSheetName,
                                  const std::string& typeLookupSheetName) {
    ParsedData data;

    OpenXLSX::XLDocument doc;
    try {
        doc.open(filePath);
    } catch (const std::exception& e) {
        throw std::runtime_error("Failed to open file '" + filePath + "': " + e.what());
    }

    auto wb = doc.workbook();

    if (!wb.sheetExists(ticketSheetName)) {
        std::cerr << "Warning: sheet '" << ticketSheetName << "' not found in " << filePath << "\n";
    } else {
        auto sheet = wb.worksheet(ticketSheetName);
        data.tickets = parseTicketSheet(sheet);
    }

    if (!wb.sheetExists(teamLookupSheetName)) {
        std::cerr << "Warning: sheet '" << teamLookupSheetName << "' not found in " << filePath << "\n";
    } else {
        auto sheet = wb.worksheet(teamLookupSheetName);
        data.teamLookup = parseTeamLookupSheet(sheet);
    }

    if (!wb.sheetExists(typeLookupSheetName)) {
        std::cerr << "Warning: sheet '" << typeLookupSheetName << "' not found in " << filePath << "\n";
    } else {
        auto sheet = wb.worksheet(typeLookupSheetName);
        data.typeLookup = parseTypeLookupSheet(sheet);
    }

    doc.close();
    return data;
}

std::vector<Ticket> ExcelParser::parseTicketSheet(OpenXLSX::XLWorksheet& sheet) {
    std::vector<Ticket> tickets;

    if (sheet.rowCount() < 2) return tickets;

    const int headerRow = 1;
    int idCol = findColumnIndex(sheet, headerRow, m_mapping.ticketIdHeader);
    int stationCol = findColumnIndex(sheet, headerRow, m_mapping.stationNameHeader);
    int teamCol = findColumnIndex(sheet, headerRow, m_mapping.teamIdHeader);
    int typeCol = findColumnIndex(sheet, headerRow, m_mapping.typeIdHeader);
    int dateCol = findColumnIndex(sheet, headerRow, m_mapping.createdDateHeader);

    if (idCol < 0) {
        std::cerr << "Error: required column '" << m_mapping.ticketIdHeader << "' not found in ticket sheet\n";
        return tickets;
    }

    int rowCount = static_cast<int>(sheet.rowCount());
    for (int row = 2; row <= rowCount; ++row) {
        std::string ticketId = readCellAsString(sheet, row, idCol);
        ticketId = trim(ticketId);

        if (ticketId.empty()) continue;

        Ticket ticket;
        ticket.ticketId = ticketId;
        ticket.stationName = (stationCol >= 0) ? trim(readCellAsString(sheet, row, stationCol)) : "";
        ticket.teamId = (teamCol >= 0) ? readCellAsInt(sheet, row, teamCol) : -1;
        ticket.typeId = (typeCol >= 0) ? readCellAsInt(sheet, row, typeCol) : -1;
        ticket.createdDate = (dateCol >= 0) ? trim(readCellAsString(sheet, row, dateCol)) : "";

        tickets.push_back(std::move(ticket));
    }

    return tickets;
}

std::unordered_map<int, TeamLookup> ExcelParser::parseTeamLookupSheet(OpenXLSX::XLWorksheet& sheet) {
    std::unordered_map<int, TeamLookup> lookup;

    if (sheet.rowCount() < 2) return lookup;

    const int headerRow = 1;
    int idCol = findColumnIndex(sheet, headerRow, m_mapping.lookupTeamIdHeader);
    int nameCol = findColumnIndex(sheet, headerRow, m_mapping.lookupTeamNameHeader);
    int typeCol = findColumnIndex(sheet, headerRow, m_mapping.lookupTeamTypeHeader);

    if (idCol < 0) {
        std::cerr << "Error: required column '" << m_mapping.lookupTeamIdHeader << "' not found in team lookup\n";
        return lookup;
    }

    int rowCount = static_cast<int>(sheet.rowCount());
    for (int row = 2; row <= rowCount; ++row) {
        int teamId = readCellAsInt(sheet, row, idCol);

        std::string teamName = (nameCol >= 0) ? trim(readCellAsString(sheet, row, nameCol)) : "";
        if (teamName.empty()) continue;

        bool isOrange = false;
        if (typeCol >= 0) {
            std::string typeStr = trim(readCellAsString(sheet, row, typeCol));
            if (!typeStr.empty()) {
                std::string lower = typeStr;
                std::transform(lower.begin(), lower.end(), lower.begin(),
                               [](unsigned char c) { return std::tolower(c); });
                std::string orangeLower = m_mapping.teamTypeOrangeValue;
                std::transform(orangeLower.begin(), orangeLower.end(), orangeLower.begin(),
                               [](unsigned char c) { return std::tolower(c); });
                isOrange = (lower == orangeLower);
            }
        }

        if (lookup.count(teamId)) {
            std::cerr << "Warning: duplicate team ID " << teamId << " in lookup; using first entry\n";
            continue;
        }

        lookup[teamId] = TeamLookup{teamId, teamName, isOrange};
    }

    return lookup;
}

std::unordered_map<int, TicketType> ExcelParser::parseTypeLookupSheet(OpenXLSX::XLWorksheet& sheet) {
    std::unordered_map<int, TicketType> lookup;

    if (sheet.rowCount() < 2) return lookup;

    const int headerRow = 1;
    int idCol = findColumnIndex(sheet, headerRow, m_mapping.lookupTypeIdHeader);
    int nameCol = findColumnIndex(sheet, headerRow, m_mapping.lookupTypeNameHeader);
    int criticalCol = findColumnIndex(sheet, headerRow, m_mapping.lookupCriticalHeader);

    if (idCol < 0) {
        std::cerr << "Error: required column '" << m_mapping.lookupTypeIdHeader << "' not found in type lookup\n";
        return lookup;
    }

    int rowCount = static_cast<int>(sheet.rowCount());
    for (int row = 2; row <= rowCount; ++row) {
        int typeId = readCellAsInt(sheet, row, idCol);

        std::string typeName = (nameCol >= 0) ? trim(readCellAsString(sheet, row, nameCol)) : "";
        if (typeName.empty()) continue;

        bool isCritical = false;
        if (criticalCol >= 0) {
            std::string critStr = trim(readCellAsString(sheet, row, criticalCol));
            if (!critStr.empty()) {
                std::string lower = critStr;
                std::transform(lower.begin(), lower.end(), lower.begin(),
                               [](unsigned char c) { return std::tolower(c); });
                isCritical = (lower == "yes" || lower == "true" || lower == "1");
            }
        }

        if (lookup.count(typeId)) {
            std::cerr << "Warning: duplicate type ID " << typeId << " in lookup; using first entry\n";
            continue;
        }

        lookup[typeId] = TicketType{typeId, typeName, isCritical};
    }

    return lookup;
}

int ExcelParser::findColumnIndex(OpenXLSX::XLWorksheet& sheet, int headerRow, const std::string& columnName) const {
    if (columnName.empty()) return -1;

    int colCount = static_cast<int>(sheet.columnCount());
    for (int col = 1; col <= colCount; ++col) {
        std::string cellValue = readCellAsString(sheet, headerRow, col);
        cellValue = trim(cellValue);
        if (cellValue == columnName) {
            return col;
        }
    }
    return -1;
}

std::string ExcelParser::readCellAsString(OpenXLSX::XLWorksheet& sheet, int row, int col) const {
    if (col < 1) return "";

    try {
        auto cell = sheet.cell(row, col);
        switch (cell.value().type()) {
            case OpenXLSX::XLValueType::String:
                return cell.value().get<std::string>();
            case OpenXLSX::XLValueType::Integer:
                return std::to_string(cell.value().get<int64_t>());
            case OpenXLSX::XLValueType::Float:
                return std::to_string(cell.value().get<double>());
            case OpenXLSX::XLValueType::Boolean:
                return cell.value().get<bool>() ? "true" : "false";
            case OpenXLSX::XLValueType::Empty:
            default:
                return "";
        }
    } catch (...) {
        return "";
    }
}

int ExcelParser::readCellAsInt(OpenXLSX::XLWorksheet& sheet, int row, int col) const {
    if (col < 1) return -1;

    try {
        auto cell = sheet.cell(row, col);
        switch (cell.value().type()) {
            case OpenXLSX::XLValueType::Integer:
                return static_cast<int>(cell.value().get<int64_t>());
            case OpenXLSX::XLValueType::Float:
                return static_cast<int>(cell.value().get<double>());
            case OpenXLSX::XLValueType::String:
                return safeStringToInt(cell.value().get<std::string>());
            default:
                return -1;
        }
    } catch (...) {
        return -1;
    }
}

int ExcelParser::safeStringToInt(const std::string& str) const {
    if (str.empty()) return -1;
    try {
        return std::stoi(trim(str));
    } catch (...) {
        return -1;
    }
}

std::string ExcelParser::trim(const std::string& str) {
    auto start = std::find_if_not(str.begin(), str.end(), [](unsigned char c) { return std::isspace(c); });
    auto end = std::find_if_not(str.rbegin(), str.rend(), [](unsigned char c) { return std::isspace(c); }).base();
    return (start < end) ? std::string(start, end) : std::string();
}
