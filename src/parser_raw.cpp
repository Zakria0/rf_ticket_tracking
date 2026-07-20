#include "parser_raw.h"
#include <OpenXLSX.hpp>
#include <algorithm>
#include <cctype>
#include <fstream>
#include <iostream>
#include <pugixml.hpp>
#include <regex>
#include <sstream>
#include <stdexcept>
#include <unordered_map>
#include <unordered_set>

namespace {

static std::string trimStr(const std::string& str) {
    auto start = std::find_if_not(str.begin(), str.end(),
                                   [](unsigned char c) { return std::isspace(c); });
    auto end = std::find_if_not(str.rbegin(), str.rend(),
                                 [](unsigned char c) { return std::isspace(c); }).base();
    return (start < end) ? std::string(start, end) : std::string();
}

int colLetterToIndex(const std::string& letters) {
    int result = 0;
    for (char c : letters) {
        if (!std::isalpha(static_cast<unsigned char>(c))) break;
        result = result * 26 + (std::toupper(static_cast<unsigned char>(c)) - 'A' + 1);
    }
    return result;
}

int cellRefColumn(const std::string& ref) {
    std::string col;
    for (char c : ref) {
        if (std::isalpha(static_cast<unsigned char>(c))) col += c;
        else break;
    }
    return colLetterToIndex(col);
}

class XlsxFastReader {
public:
    XlsxFastReader(const std::string& filePath) {
        m_zip.open(filePath);
        parseSharedStrings();
        parseWorkbook();
    }

    bool hasSheet(const std::string& name) const {
        return m_sheetFiles.find(name) != m_sheetFiles.end();
    }

    const std::vector<std::string>& sheetNames() const { return m_sheetNames; }

    std::string getSheetXml(const std::string& sheetName) const {
        auto it = m_sheetFiles.find(sheetName);
        if (it == m_sheetFiles.end()) return "";
        try {
            return m_zip.getEntry(it->second);
        } catch (...) {
            return "";
        }
    }

    std::string sharedString(uint32_t index) const {
        if (index < m_sharedStrings.size()) return m_sharedStrings[index];
        return "";
    }

    std::string cellValue(const pugi::xml_node& cellNode) const {
        auto tAttr = cellNode.attribute("t");
        std::string cellType = tAttr ? tAttr.value() : "";

        if (cellType == "s") {
            auto vNode = cellNode.child("v");
            if (!vNode) return "";
            try {
                int idx = std::stoi(vNode.text().as_string());
                return sharedString(static_cast<uint32_t>(idx));
            } catch (...) {
                return "";
            }
        }
        if (cellType == "str" || cellType == "inlineStr") {
            auto isNode = cellNode.child("is");
            if (isNode) {
                auto tNode = isNode.child("t");
                if (tNode) return tNode.text().as_string();
            }
            return "";
        }
        auto vNode = cellNode.child("v");
        if (vNode) return vNode.text().as_string();
        return "";
    }

    static pugi::xml_node findChild(const pugi::xml_node& parent, const char* localName) {
        auto nsNode = parent.child(
            (std::string("http://schemas.openxmlformats.org/spreadsheetml/2006/main ") + localName).c_str());
        if (nsNode) return nsNode;
        return parent.child(localName);
    }

private:
    void parseSharedStrings() {
        std::string xml;
        try {
            xml = m_zip.getEntry("xl/sharedStrings.xml");
        } catch (...) {
            return;
        }
        if (xml.empty()) return;

        pugi::xml_document doc;
        if (!doc.load_string(xml.c_str())) return;

        auto sst = findChild(doc, "sst");
        if (!sst) return;

        for (auto si = sst.child("si"); si; si = si.next_sibling("si")) {
            auto t = si.child("t");
            if (t) {
                m_sharedStrings.push_back(t.text().as_string());
                continue;
            }
            auto r = si.child("r");
            std::string text;
            while (r) {
                auto rt = r.child("t");
                if (rt) text += rt.text().as_string();
                r = r.next_sibling("r");
            }
            m_sharedStrings.push_back(text);
        }
    }

    void parseWorkbook() {
        std::string xml;
        try {
            xml = m_zip.getEntry("xl/workbook.xml");
        } catch (...) {
            return;
        }
        if (xml.empty()) return;

        pugi::xml_document doc;
        if (!doc.load_string(xml.c_str())) return;

        auto workbook = findChild(doc, "workbook");
        if (!workbook) return;

        auto sheets = findChild(workbook, "sheets");
        if (!sheets) return;

        std::unordered_map<std::string, std::string> rIdMap;
        for (auto sheet = sheets.child("sheet"); sheet; sheet = sheet.next_sibling("sheet")) {
            std::string name = sheet.attribute("name").value();
            std::string rId = sheet.attribute("r:id").value();
            m_sheetNames.push_back(name);
            rIdMap[name] = rId;
        }

        parseRelationships(rIdMap);
    }

    void parseRelationships(const std::unordered_map<std::string, std::string>& rIdMap) {
        std::string xml;
        try {
            xml = m_zip.getEntry("xl/_rels/workbook.xml.rels");
        } catch (...) {
            return;
        }
        if (xml.empty()) return;

        pugi::xml_document doc;
        if (!doc.load_string(xml.c_str())) return;

        auto rels = findChild(doc, "Relationships");
        if (!rels) return;

        std::unordered_map<std::string, std::string> targetMap;
        for (auto rel = rels.child("Relationship"); rel; rel = rel.next_sibling("Relationship")) {
            std::string rId = rel.attribute("Id").value();
            std::string target = rel.attribute("Target").value();
            targetMap[rId] = "xl/" + target;
        }

        for (auto& [name, rId] : rIdMap) {
            auto it = targetMap.find(rId);
            if (it != targetMap.end()) {
                m_sheetFiles[name] = it->second;
            }
        }
    }

    mutable OpenXLSX::XLZipArchive m_zip;
    std::vector<std::string> m_sharedStrings;
    std::vector<std::string> m_sheetNames;
    std::unordered_map<std::string, std::string> m_sheetFiles;
};

int scoreFlatSheet(const pugi::xml_node& sheetDataNode, const XlsxFastReader& reader) {
    int score = 0;
    int sampleRows = 0;

    static const std::regex ticketPattern(R"(^\d{4})");
    static const std::regex edsPattern(R"(\d{6})");

    for (auto row = sheetDataNode.child("row"); row && sampleRows < 50; row = row.next_sibling("row")) {
        int r = row.attribute("r").as_int();
        if (r <= 1) continue;

        std::string aVal, bVal, dVal;
        for (auto cell = row.child("c"); cell; cell = cell.next_sibling("c")) {
            int col = cellRefColumn(cell.attribute("r").value());
            std::string val = trimStr(reader.cellValue(cell));
            if (col == 1) aVal = val;
            else if (col == 2) bVal = val;
            else if (col == 4) dVal = val;
            if (col >= 4) break;
        }

        if (aVal.empty() || dVal.empty()) continue;
        ++sampleRows;

        if (std::regex_search(aVal, ticketPattern)) score += 1;
        if (!bVal.empty() && std::regex_match(bVal, edsPattern)) score += 2;

        std::string dUpper = dVal;
        std::transform(dUpper.begin(), dUpper.end(), dUpper.begin(),
                       [](unsigned char c) { return std::toupper(c); });
        if (dUpper.find("RF UNIT") != std::string::npos) score += 2;
    }

    return sampleRows > 0 ? score : 0;
}

int countDataRows(const pugi::xml_node& sheetDataNode) {
    int count = 0;
    for (auto row = sheetDataNode.child("row"); row; row = row.next_sibling("row")) {
        ++count;
    }
    return count;
}

RawTicket makeTicket(const std::string& ticket, const std::string& edsId,
                     const std::string& edsName, const std::string& alarm) {
    RawTicket t;
    t.ticketId  = ticket;
    t.edsIdStr  = edsId;
    t.edsName   = edsName;
    t.alarmName = alarm;
    t.edsId     = -1;
    try { t.edsId = std::stoi(edsId); } catch (...) {}
    return t;
}

static std::vector<RawTicket> parseStandardFormat(XlsxFastReader& reader);
static std::vector<RawTicket> parseOldFormat(XlsxFastReader& reader);

} // anonymous namespace

std::vector<RawTicket> RawDataParser::parseFile(const std::string& filePath) {
    std::string ext;
    size_t dotPos = filePath.rfind('.');
    if (dotPos != std::string::npos) {
        ext = filePath.substr(dotPos);
        std::transform(ext.begin(), ext.end(), ext.begin(),
                       [](unsigned char c) { return std::tolower(c); });
    }

    if (ext == ".tsv" || ext == ".txt") {
        return parseTsvFile(filePath);
    }

    XlsxFastReader reader(filePath);

    std::vector<RawTicket> tickets;
    if (reader.hasSheet("Rapport 2") && reader.hasSheet("Rapport 3")) {
        std::cout << "Standard format: Rapport 2 + Rapport 3\n";
        tickets = parseStandardFormat(reader);
    } else {
        std::cout << "Standard Rapport 2/3 not found. Searching for old format...\n";
        tickets = parseOldFormat(reader);
    }

    std::cout << "Parsed " << tickets.size() << " unique tickets from XLSX\n";
    return tickets;
}

std::string RawDataParser::trim(const std::string& str) {
    auto start = std::find_if_not(str.begin(), str.end(),
                                   [](unsigned char c) { return std::isspace(c); });
    auto end = std::find_if_not(str.rbegin(), str.rend(),
                                 [](unsigned char c) { return std::isspace(c); }).base();
    return (start < end) ? std::string(start, end) : std::string();
}

namespace {

static std::vector<RawTicket> parseStandardFormat(XlsxFastReader& reader) {
    std::string xml2 = reader.getSheetXml("Rapport 2");
    std::string xml3 = reader.getSheetXml("Rapport 3");

    pugi::xml_document doc2, doc3;
    if (!doc2.load_string(xml2.c_str()) || !doc3.load_string(xml3.c_str())) {
        throw std::runtime_error("Failed to parse Rapport 2 or Rapport 3 XML");
    }

    auto sheetData2 = XlsxFastReader::findChild(XlsxFastReader::findChild(doc2, "worksheet"), "sheetData");
    auto sheetData3 = XlsxFastReader::findChild(XlsxFastReader::findChild(doc3, "worksheet"), "sheetData");
    if (!sheetData2 || !sheetData3) {
        throw std::runtime_error("Missing sheetData in Rapport 2 or Rapport 3");
    }

    int ticketCol = 11, edsCol = 5, nameCol = 6;
    for (auto row = sheetData2.child("row"); row; row = row.next_sibling("row")) {
        if (row.attribute("r").as_int() != 2) continue;
        for (auto cell = row.child("c"); cell; cell = cell.next_sibling("c")) {
            std::string val = trimStr(reader.cellValue(cell));
            if (val == "N\xc2\xb0 ticket") ticketCol = cellRefColumn(cell.attribute("r").value());
            else if (val == "Dernier EDS actif") edsCol = cellRefColumn(cell.attribute("r").value());
            else if (val == "Nom EDS activ\xc3\xa9 dernier") nameCol = cellRefColumn(cell.attribute("r").value());
        }
        break;
    }

    std::cout << "Rapport 2 columns: ticket=" << ticketCol
              << ", eds=" << edsCol << ", edsname=" << nameCol << "\n";

    std::unordered_map<std::string, std::string> alarmMap;
    for (auto row = sheetData3.child("row"); row; row = row.next_sibling("row")) {
        int r = row.attribute("r").as_int();
        if (r < 2) continue;
        std::string ticket, alarm;
        for (auto cell = row.child("c"); cell; cell = cell.next_sibling("c")) {
            int col = cellRefColumn(cell.attribute("r").value());
            std::string val = trimStr(reader.cellValue(cell));
            if (col == 1) ticket = val;
            else if (col == 10) alarm = val;
        }
        if (!ticket.empty()) alarmMap[ticket] = alarm;
    }
    std::cout << "Rapport 3: " << alarmMap.size() << " unique ticket->alarm mappings\n";

    std::vector<RawTicket> tickets;
    std::unordered_set<std::string> seenTickets;
    int matched = 0;
    int progress = 0;

    for (auto row = sheetData2.child("row"); row; row = row.next_sibling("row")) {
        int r = row.attribute("r").as_int();
        if (r < 3) continue;

        std::string ticket, edsId, edsName;
        for (auto cell = row.child("c"); cell; cell = cell.next_sibling("c")) {
            int col = cellRefColumn(cell.attribute("r").value());
            if (col > ticketCol && col > edsCol && col > nameCol) break;
            std::string val = trimStr(reader.cellValue(cell));
            if (col == ticketCol) ticket = val;
            else if (col == edsCol) edsId = val;
            else if (col == nameCol) edsName = val;
        }
        if (ticket.empty() || seenTickets.count(ticket)) continue;

        auto it = alarmMap.find(ticket);
        std::string alarm = (it != alarmMap.end()) ? it->second : "";
        if (!alarm.empty()) ++matched;

        seenTickets.insert(ticket);
        tickets.push_back(makeTicket(ticket, edsId, edsName, alarm));

        if (++progress % 2000 == 0) {
            std::cout << "  Processed " << progress << " rows...\n";
        }
    }

    std::cout << "Rapport 2: " << tickets.size() << " unique tickets, "
              << matched << " with alarm info\n";

    return tickets;
}

static std::vector<RawTicket> parseOldFormat(XlsxFastReader& reader) {
    const auto& allNames = reader.sheetNames();

    struct Candidate {
        std::string name;
        int score;
        int rowCount;
    };
    std::vector<Candidate> candidates;

    for (const auto& name : allNames) {
        if (name.find("_xlnm") != std::string::npos) continue;

        std::string xml = reader.getSheetXml(name);
        if (xml.empty()) continue;

        pugi::xml_document doc;
        if (!doc.load_string(xml.c_str())) continue;

        auto worksheetNode = XlsxFastReader::findChild(doc, "worksheet");
        auto sheetData = XlsxFastReader::findChild(worksheetNode, "sheetData");
        if (!sheetData) continue;

        int rc = countDataRows(sheetData);
        if (rc <= 100) continue;

        int sc = scoreFlatSheet(sheetData, reader);
        std::cout << "  Sheet '" << name << "': " << rc << " rows, score=" << sc << "\n";
        candidates.push_back({name, sc, rc});
    }

    if (candidates.empty()) {
        throw std::runtime_error("No suitable sheet found in old-format XLSX");
    }

    auto best = std::max_element(candidates.begin(), candidates.end(),
        [](const Candidate& a, const Candidate& b) { return a.score < b.score; });

    if (best->score == 0) {
        throw std::runtime_error("No suitable sheet found in old-format XLSX");
    }

    std::cout << "Old format: using '" << best->name << "', " << best->rowCount << " rows\n";

    std::string xml = reader.getSheetXml(best->name);
    pugi::xml_document doc;
    if (!doc.load_string(xml.c_str())) {
        throw std::runtime_error("Failed to parse sheet XML");
    }

    auto sheetData = XlsxFastReader::findChild(XlsxFastReader::findChild(doc, "worksheet"), "sheetData");
    if (!sheetData) {
        throw std::runtime_error("Missing sheetData in old-format sheet");
    }

    std::vector<RawTicket> tickets;
    std::unordered_set<std::string> seenTickets;

    for (auto row = sheetData.child("row"); row; row = row.next_sibling("row")) {
        int r = row.attribute("r").as_int();
        if (r <= 1) continue;

        std::string ticket, edsId, alarm;
        for (auto cell = row.child("c"); cell; cell = cell.next_sibling("c")) {
            int col = cellRefColumn(cell.attribute("r").value());
            if (col > 4) break;
            std::string val = trimStr(reader.cellValue(cell));
            if (col == 1) ticket = val;
            else if (col == 2) edsId = val;
            else if (col == 4) alarm = val;
        }
        if (ticket.empty() || seenTickets.count(ticket)) continue;

        seenTickets.insert(ticket);
        tickets.push_back(makeTicket(ticket, edsId, "", alarm));
    }

    return tickets;
}

} // anonymous namespace

std::vector<RawTicket> RawDataParser::parseTsvFile(const std::string& filePath) {
    std::vector<RawTicket> tickets;
    std::ifstream file(filePath);
    if (!file.is_open()) {
        throw std::runtime_error("Failed to open file: " + filePath);
    }

    std::string line;
    if (!std::getline(file, line)) return tickets;

    int rowCount = 0;
    while (std::getline(file, line)) {
        rowCount++;
        std::vector<std::string> cols;
        std::string current;
        for (char c : line) {
            if (c == '\t') { cols.push_back(current); current.clear(); }
            else current += c;
        }
        cols.push_back(current);

        if (cols.size() < 4) continue;

        std::string ticketId = trim(cols[0]);
        if (ticketId.empty()) continue;

        tickets.push_back(makeTicket(ticketId, trim(cols[1]), trim(cols[2]), trim(cols[3])));
    }

    std::cout << "Parsed " << tickets.size() << " rows from TSV\n";
    return tickets;
}
