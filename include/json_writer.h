#ifndef RF_TICKET_TRACKING_JSON_WRITER_H
#define RF_TICKET_TRACKING_JSON_WRITER_H

#include "types.h"
#include <string>
#include <vector>

class JsonWriter {
public:
    void write(const std::vector<WeeklyStats>& subcontractors,
               const std::vector<WeeklyStats>& orangeRemoteTeam,
               const OutputMetadata& metadata,
               const std::string& outputPath);

private:
    static std::string escapeJson(const std::string& str);
};

#endif
