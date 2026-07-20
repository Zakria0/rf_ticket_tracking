#include "json_writer.h"
#include <fstream>
#include <nlohmann/json.hpp>
#include <stdexcept>

void JsonWriter::write(const std::vector<WeeklyStats>& subcontractors,
                        const std::vector<WeeklyStats>& orangeRemoteTeam,
                        const OutputMetadata& metadata,
                        const std::string& outputPath) {
    nlohmann::json output;

    output["metadata"]["thisWeekLabel"] = metadata.thisWeekLabel;
    output["metadata"]["lastWeekLabel"] = metadata.lastWeekLabel;
    output["metadata"]["generatedAt"] = metadata.generatedAt;

    nlohmann::json subArr = nlohmann::json::array();
    for (const auto& s : subcontractors) {
        nlohmann::json entry;
        entry["groupName"] = s.groupName;
        entry["totalThisWeek"] = s.totalThisWeek;
        entry["addedThisWeek"] = s.addedThisWeek;
        entry["solvedThisWeek"] = s.solvedThisWeek;
        entry["totalLastWeek"] = s.totalLastWeek;
        if (s.addedLastWeek >= 0) {
            entry["addedLastWeek"] = s.addedLastWeek;
        } else {
            entry["addedLastWeek"] = nullptr;
        }
        if (s.solvedLastWeek >= 0) {
            entry["solvedLastWeek"] = s.solvedLastWeek;
        } else {
            entry["solvedLastWeek"] = nullptr;
        }
        entry["criticalOpen"] = s.criticalOpen;
        subArr.push_back(entry);
    }
    output["subcontractors"] = subArr;

    nlohmann::json orangeArr = nlohmann::json::array();
    for (const auto& s : orangeRemoteTeam) {
        nlohmann::json entry;
        entry["groupName"] = s.groupName;
        entry["totalThisWeek"] = s.totalThisWeek;
        entry["addedThisWeek"] = s.addedThisWeek;
        entry["solvedThisWeek"] = s.solvedThisWeek;
        entry["totalLastWeek"] = s.totalLastWeek;
        if (s.addedLastWeek >= 0) {
            entry["addedLastWeek"] = s.addedLastWeek;
        } else {
            entry["addedLastWeek"] = nullptr;
        }
        if (s.solvedLastWeek >= 0) {
            entry["solvedLastWeek"] = s.solvedLastWeek;
        } else {
            entry["solvedLastWeek"] = nullptr;
        }
        entry["criticalOpen"] = s.criticalOpen;
        orangeArr.push_back(entry);
    }
    output["orangeRemoteTeam"] = orangeArr;

    std::ofstream file(outputPath);
    if (!file.is_open()) {
        throw std::runtime_error("Failed to open output file for writing: " + outputPath);
    }

    file << output.dump(2);
    if (!file.good()) {
        throw std::runtime_error("Failed to write JSON to: " + outputPath);
    }
}

std::string JsonWriter::escapeJson(const std::string& str) {
    std::string result;
    result.reserve(str.size());
    for (char c : str) {
        switch (c) {
            case '"':  result += "\\\""; break;
            case '\\': result += "\\\\"; break;
            case '\b': result += "\\b";  break;
            case '\f': result += "\\f";  break;
            case '\n': result += "\\n";  break;
            case '\r': result += "\\r";  break;
            case '\t': result += "\\t";  break;
            default:   result += c;      break;
        }
    }
    return result;
}
