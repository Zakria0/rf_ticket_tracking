#ifndef RF_TICKET_TRACKING_PARSER_H
#define RF_TICKET_TRACKING_PARSER_H

#include "types.h"
#include <OpenXLSX.hpp>
#include <string>

class ExcelParser {
public:
    explicit ExcelParser(const ColumnMapping& mapping = ColumnMapping{});

    ParsedData loadFile(const std::string& filePath, const std::string& ticketSheetName = "Tickets",
                        const std::string& teamLookupSheetName = "Teams",
                        const std::string& typeLookupSheetName = "Types");

private:
    ColumnMapping m_mapping;

    std::vector<Ticket> parseTicketSheet(OpenXLSX::XLWorksheet& sheet);
    std::unordered_map<int, TeamLookup> parseTeamLookupSheet(OpenXLSX::XLWorksheet& sheet);
    std::unordered_map<int, TicketType> parseTypeLookupSheet(OpenXLSX::XLWorksheet& sheet);

    int findColumnIndex(OpenXLSX::XLWorksheet& sheet, int headerRow, const std::string& columnName) const;
    std::string readCellAsString(OpenXLSX::XLWorksheet& sheet, int row, int col) const;
    int readCellAsInt(OpenXLSX::XLWorksheet& sheet, int row, int col) const;
    int safeStringToInt(const std::string& str) const;

    static std::string trim(const std::string& str);
};

#endif
