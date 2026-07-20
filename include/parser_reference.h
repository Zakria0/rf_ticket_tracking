#ifndef RF_TICKET_TRACKING_PARSER_REFERENCE_H
#define RF_TICKET_TRACKING_PARSER_REFERENCE_H

#include "types.h"
#include <OpenXLSX.hpp>
#include <string>

class ReferenceParser {
public:
    ReferenceData parseFile(const std::string& filePath);

private:
    static std::string readCellAsString(OpenXLSX::XLWorksheet& sheet, int row, int col);
    static int readCellAsInt(OpenXLSX::XLWorksheet& sheet, int row, int col);
    static std::string trim(const std::string& str);
};

#endif
