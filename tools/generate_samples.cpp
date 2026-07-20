#include <OpenXLSX.hpp>
#include <filesystem>
#include <iostream>
#include <vector>
#include <string>

namespace fs = std::filesystem;

static void createSheet(OpenXLSX::XLWorksheet& sheet,
                        const std::vector<std::vector<std::string>>& data) {
    for (size_t r = 0; r < data.size(); ++r) {
        for (size_t c = 0; c < data[r].size(); ++c) {
            sheet.cell(static_cast<int>(r + 1), static_cast<int>(c + 1)).value() = data[r][c];
        }
    }
}

static void createSampleFile(const std::string& path,
                              const std::vector<std::vector<std::string>>& tickets,
                              const std::vector<std::vector<std::string>>& teams,
                              const std::vector<std::vector<std::string>>& types) {
    OpenXLSX::XLDocument doc;
    doc.create(path);

    doc.workbook().addWorksheet("Tickets");
    doc.workbook().addWorksheet("Teams");
    doc.workbook().addWorksheet("Types");

    auto ticketSheet = doc.workbook().worksheet("Tickets");
    createSheet(ticketSheet, tickets);

    auto teamSheet = doc.workbook().worksheet("Teams");
    createSheet(teamSheet, teams);

    auto typeSheet = doc.workbook().worksheet("Types");
    createSheet(typeSheet, types);

    doc.save();
    doc.close();
}

int main() {
    std::string sampleDir = "sample_data";
    fs::create_directories(sampleDir);

    const std::vector<std::vector<std::string>> types = {
        {"Type ID", "Type Name", "Critical"},
        {"1", "RF Issue", "Yes"},
        {"2", "Battery Issue", "Yes"},
        {"3", "Power Outage", "Yes"},
        {"4", "Configuration Error", "No"},
        {"5", "Routine Maintenance", "No"},
    };

    const std::vector<std::vector<std::string>> teams = {
        {"Team ID", "Team Name", "Team Type"},
        {"1", "SubContractor-Alpha", "Subcontractor"},
        {"2", "SubContractor-Beta", "Subcontractor"},
        {"3", "SubContractor-Gamma", "Subcontractor"},
        {"10", "Orange-Remote-North", "Orange"},
        {"11", "Orange-Remote-South", "Orange"},
    };

    const std::vector<std::vector<std::string>> week1Tickets = {
        {"Ticket ID", "Station Name", "Team ID", "Type ID", "Created Date"},
        {"T001", "NodeB-Rabat-01", "1", "1", "2026-06-01"},
        {"T002", "NodeB-Casa-02", "1", "2", "2026-06-02"},
        {"T003", "NodeB-Marrakech-03", "2", "3", "2026-06-03"},
        {"T004", "NodeB-Tanger-04", "3", "4", "2026-06-04"},
        {"T005", "NodeB-Fes-05", "10", "1", "2026-06-05"},
        {"T006", "NodeB-Agadir-06", "11", "2", "2026-06-06"},
        {"T007", "NodeB-Oujda-07", "1", "5", "2026-06-07"},
        {"T008", "NodeB-Rabat-08", "2", "1", "2026-06-08"},
        {"T009", "NodeB-Casa-09", "10", "4", "2026-06-09"},
        {"T010", "NodeB-Meknes-10", "3", "3", "2026-06-10"},
    };

    const std::vector<std::vector<std::string>> week2Tickets = {
        {"Ticket ID", "Station Name", "Team ID", "Type ID", "Created Date"},
        {"T002", "NodeB-Casa-02", "1", "2", "2026-06-02"},
        {"T003", "NodeB-Marrakech-03", "2", "3", "2026-06-03"},
        {"T006", "NodeB-Agadir-06", "11", "2", "2026-06-06"},
        {"T007", "NodeB-Oujda-07", "1", "5", "2026-06-07"},
        {"T008", "NodeB-Rabat-08", "2", "1", "2026-06-08"},
        {"T011", "NodeB-ElJadida-11", "1", "1", "2026-06-11"},
        {"T012", "NodeB-Nador-12", "2", "3", "2026-06-12"},
        {"T013", "NodeB-Kenitra-13", "10", "5", "2026-06-13"},
        {"T014", "NodeB-Tetouan-14", "3", "2", "2026-06-14"},
    };

    const std::vector<std::vector<std::string>> week3Tickets = {
        {"Ticket ID", "Station Name", "Team ID", "Type ID", "Created Date"},
        {"T003", "NodeB-Marrakech-03", "2", "3", "2026-06-03"},
        {"T006", "NodeB-Agadir-06", "11", "2", "2026-06-06"},
        {"T011", "NodeB-ElJadida-11", "1", "1", "2026-06-11"},
        {"T012", "NodeB-Nador-12", "2", "3", "2026-06-12"},
        {"T013", "NodeB-Kenitra-13", "10", "5", "2026-06-13"},
        {"T015", "NodeB-Safi-15", "1", "4", "2026-06-15"},
        {"T016", "NodeB-BeniMellal-16", "3", "1", "2026-06-16"},
        {"T017", "NodeB-Errachidia-17", "10", "2", "2026-06-17"},
    };

    createSampleFile(sampleDir + "/tickets_2026W23.xlsx", week1Tickets, teams, types);
    createSampleFile(sampleDir + "/tickets_2026W24.xlsx", week2Tickets, teams, types);
    createSampleFile(sampleDir + "/tickets_2026W25.xlsx", week3Tickets, teams, types);

    std::cout << "Sample files created in " << sampleDir << "/\n";
    std::cout << "  tickets_2026W23.xlsx — 10 tickets\n";
    std::cout << "  tickets_2026W24.xlsx — 9 tickets\n";
    std::cout << "  tickets_2026W25.xlsx — 8 tickets\n\n";

    std::cout << "Try: ./rf_ticket_tracker --current sample_data/tickets_2026W25.xlsx "
              << "--previous sample_data/tickets_2026W24.xlsx "
              << "--before-previous sample_data/tickets_2026W23.xlsx\n";

    return 0;
}
