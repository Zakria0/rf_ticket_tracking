#ifndef RF_TICKET_TRACKING_EXCEL_WRITER_H
#define RF_TICKET_TRACKING_EXCEL_WRITER_H

#include "types.h"
#include <string>

class ExcelWriter {
public:
    void write(const OutputTables& output, const std::string& outputPath);
};

#endif
