#include "excel_writer.h"
#include "types.h"
#include <OpenXLSX.hpp>
#include <iostream>
#include <sstream>

static void writeCell(OpenXLSX::XLWorksheet& sheet, int row, int col, const std::string& value) {
    sheet.cell(row, col).value() = value;
}

static void writeCell(OpenXLSX::XLWorksheet& sheet, int row, int col, int value) {
    sheet.cell(row, col).value() = value;
}

static void writeTableBlock(OpenXLSX::XLWorksheet& sheet, int startRow, int startCol,
                              const std::string& title,
                              const OutputTables::ProviderTable& table,
                              int weekNumber) {
    writeCell(sheet, startRow, startCol, title);
    writeCell(sheet, startRow, startCol + 1, "W" + std::to_string(weekNumber));

    writeCell(sheet, startRow + 1, startCol, "Out");
    writeCell(sheet, startRow + 1, startCol + 1, -table.criticalSolved);

    writeCell(sheet, startRow + 2, startCol, "Backlog");
    writeCell(sheet, startRow + 2, startCol + 1, table.criticalBacklog);

    writeCell(sheet, startRow + 3, startCol, "IN");
    writeCell(sheet, startRow + 3, startCol + 1, table.criticalAdded);
}

static void writeTableBlockNonCrit(OpenXLSX::XLWorksheet& sheet, int startRow, int startCol,
                                     const std::string& title,
                                     const OutputTables::ProviderTable& table,
                                     int weekNumber) {
    writeCell(sheet, startRow, startCol, title);
    writeCell(sheet, startRow, startCol + 1, "W" + std::to_string(weekNumber));

    writeCell(sheet, startRow + 1, startCol, "Out");
    writeCell(sheet, startRow + 1, startCol + 1, -table.nonCriticalSolved);

    writeCell(sheet, startRow + 2, startCol, "Backlog");
    writeCell(sheet, startRow + 2, startCol + 1, table.nonCriticalBacklog);

    writeCell(sheet, startRow + 3, startCol, "IN");
    writeCell(sheet, startRow + 3, startCol + 1, table.nonCriticalAdded);
}

void ExcelWriter::write(const OutputTables& output, const std::string& outputPath) {
    OpenXLSX::XLDocument doc;
    doc.create(outputPath);

    doc.workbook().addWorksheet("Final");
    doc.workbook().addWorksheet("status par Presta");

    auto finalSheet = doc.workbook().worksheet("Final");
    writeTableBlock(finalSheet, 1, 1, "TT Critique TMC Radio", output.tmcRadio, output.weekNumber);
    writeTableBlockNonCrit(finalSheet, 1, 7, "TT Non Critique TMC Radio", output.tmcRadio, output.weekNumber);

    writeTableBlock(finalSheet, 7, 1, "TT Critique Presta", output.presta, output.weekNumber);
    writeTableBlockNonCrit(finalSheet, 7, 7, "TT Non Critique Presta", output.presta, output.weekNumber);

    auto prestaSheet = doc.workbook().worksheet("status par Presta");
    writeTableBlock(prestaSheet, 1, 1, "TT Critique BTSCOM", output.btscom, output.weekNumber);
    writeTableBlockNonCrit(prestaSheet, 1, 8, "TT Non critique pour BTSCOM", output.btscom, output.weekNumber);

    writeTableBlock(prestaSheet, 7, 1, "TT Critique pour Circet", output.circet, output.weekNumber);
    writeTableBlockNonCrit(prestaSheet, 7, 8, "TT Non critique pour Circet", output.circet, output.weekNumber);

    writeTableBlock(prestaSheet, 13, 1, "TT Critique pour Nomatis", output.nomatis, output.weekNumber);
    writeTableBlockNonCrit(prestaSheet, 13, 8, "TT Non critique pour Nomatis", output.nomatis, output.weekNumber);

    doc.save();
    doc.close();

    std::cout << "Output written to " << outputPath << "\n";
    std::cout << "  Sheet 'Final': 4 tables (TMC Radio critical/non-critical, Presta critical/non-critical)\n";
    std::cout << "  Sheet 'status par Presta': 6 tables (BTScom, Circet, Nomatis)\n";
}
