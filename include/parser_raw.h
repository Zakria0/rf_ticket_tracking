#ifndef RF_TICKET_TRACKING_PARSER_RAW_H
#define RF_TICKET_TRACKING_PARSER_RAW_H

#include "types.h"
#include <string>
#include <vector>

class RawDataParser {
public:
    std::vector<RawTicket> parseFile(const std::string& filePath);

private:
    static std::string trim(const std::string& str);
    static std::vector<RawTicket> parseTsvFile(const std::string& filePath);
};

#endif
