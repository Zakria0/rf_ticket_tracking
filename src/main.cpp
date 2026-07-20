#include "aggregator.h"
#include "alarm_classifier.h"
#include "config.h"
#include "diff_engine.h"
#include "excel_writer.h"
#include "parser_raw.h"
#include "parser_reference.h"
#include "types.h"

#include <algorithm>
#include <ctime>
#include <filesystem>
#include <fstream>
#include <iomanip>
#include <iostream>
#include <nlohmann/json.hpp>
#include <regex>
#include <sstream>
#include <stdexcept>
#include <string>
#include <unordered_set>

namespace fs = std::filesystem;
using json = nlohmann::json;

struct CliOptions {
    std::string currentFile;
    std::string previousFile;
    std::string referenceFile;
    std::string outputFile = "Update_Status_output.xlsx";
    std::string configFile;
    std::string inputDir;
    int maxBackups = 10;
    int backlogSeedCrit = -1;
    int backlogSeedNonCrit = -1;
    int inSeedCrit = -1;
    int inSeedNonCrit = -1;
    bool showHelp = false;
};

static CliOptions parseArgs(int argc, char* argv[]) {
    CliOptions opts;
    for (int i = 1; i < argc; ++i) {
        std::string arg = argv[i];
        if (arg == "--help" || arg == "-h") {
            opts.showHelp = true;
            return opts;
        } else if (arg == "--current" && i + 1 < argc) {
            opts.currentFile = argv[++i];
        } else if (arg == "--previous" && i + 1 < argc) {
            opts.previousFile = argv[++i];
        } else if (arg == "--reference" && i + 1 < argc) {
            opts.referenceFile = argv[++i];
        } else if (arg == "--output" && i + 1 < argc) {
            opts.outputFile = argv[++i];
        } else if (arg == "--config" && i + 1 < argc) {
            opts.configFile = argv[++i];
        } else if (arg == "--input-dir" && i + 1 < argc) {
            opts.inputDir = argv[++i];
        } else if (arg == "--max-backups" && i + 1 < argc) {
            opts.maxBackups = std::stoi(argv[++i]);
        } else if (arg == "--backlog-seed-crit" && i + 1 < argc) {
            opts.backlogSeedCrit = std::stoi(argv[++i]);
        } else if (arg == "--backlog-seed-nc" && i + 1 < argc) {
            opts.backlogSeedNonCrit = std::stoi(argv[++i]);
        } else if (arg == "--in-seed-crit" && i + 1 < argc) {
            opts.inSeedCrit = std::stoi(argv[++i]);
        } else if (arg == "--in-seed-nc" && i + 1 < argc) {
            opts.inSeedNonCrit = std::stoi(argv[++i]);
        } else {
            throw std::runtime_error("Unknown argument: " + arg);
        }
    }
    return opts;
}

static fs::path findConfigFile(const std::string& explicitPath, const char* argv0) {
    if (!explicitPath.empty() && fs::exists(explicitPath)) {
        return fs::path(explicitPath);
    }
    fs::path exeDir = fs::path(argv0).parent_path();
    for (const auto& candidate : {
        fs::path("rf_config.json"),
        fs::path("config.json"),
        exeDir / "rf_config.json",
        exeDir / "config.json"}) {
        if (fs::exists(candidate)) return candidate;
    }
    return {};
}

static void loadConfig(CliOptions& opts, const fs::path& configPath) {
    if (configPath.empty()) return;

    std::ifstream f(configPath);
    if (!f.is_open()) return;

    json cfg;
    try {
        cfg = json::parse(f);
    } catch (...) {
        std::cerr << "Warning: failed to parse config file: " << configPath << "\n";
        return;
    }

    std::cout << "Loaded config: " << configPath << "\n";

    if (opts.inputDir.empty() && cfg.contains("input_directory"))
        opts.inputDir = cfg.value("input_directory", "");

    if (opts.referenceFile.empty() && cfg.contains("reference_file"))
        opts.referenceFile = cfg.value("reference_file", "");

    if (opts.outputFile == "Update_Status_output.xlsx" && cfg.contains("output_directory")) {
        std::string outDir = cfg.value("output_directory", "");
        std::string outFile = cfg.value("output_filename", "Update_Status_output.xlsx");
        if (!outDir.empty()) {
            opts.outputFile = outDir + "/" + outFile;
        }
    }
    if (cfg.contains("max_backups"))
        opts.maxBackups = cfg.value("max_backups", 10);
}

static std::pair<std::string, std::string> autoDiscoverFiles(const std::string& inputDir) {
    std::vector<std::pair<fs::path, std::tm>> datedFiles;
    std::regex datePattern(R"((\d{2})[_/](\d{2})[_/](\d{4}))");

    if (!fs::exists(inputDir) || !fs::is_directory(inputDir)) {
        throw std::runtime_error("Input directory not found: " + inputDir);
    }

    for (const auto& entry : fs::directory_iterator(inputDir)) {
        if (!entry.is_regular_file()) continue;
        std::string ext = entry.path().extension().string();
        std::string extLower = ext;
        std::transform(extLower.begin(), extLower.end(), extLower.begin(),
                       [](unsigned char c) { return std::tolower(c); });
        if (extLower != ".xlsx" && extLower != ".tsv" && extLower != ".txt") continue;

        std::string stem = entry.path().stem().string();
        std::smatch match;
        if (std::regex_search(stem, match, datePattern)) {
            std::tm t = {};
            t.tm_mday = std::stoi(match[1].str());
            t.tm_mon  = std::stoi(match[2].str()) - 1;
            t.tm_year = std::stoi(match[3].str()) - 1900;
            t.tm_isdst = -1;
            datedFiles.emplace_back(fs::canonical(entry.path()), t);
        }
    }

    if (datedFiles.size() < 2) {
        throw std::runtime_error(
            "Need at least 2 dated files in input dir. Found: " +
            std::to_string(datedFiles.size()));
    }

    std::sort(datedFiles.begin(), datedFiles.end(),
        [](const auto& a, const auto& b) {
            return std::mktime(const_cast<std::tm*>(&a.second)) <
                   std::mktime(const_cast<std::tm*>(&b.second));
        });

    auto prev = datedFiles[datedFiles.size() - 2].first.string();
    auto curr = datedFiles[datedFiles.size() - 1].first.string();

    std::cout << "Auto-discovered files:\n";
    std::cout << "  Previous week: " << prev << "\n";
    std::cout << "  Current week:  " << curr << "\n";

    return {prev, curr};
}

static int isoWeekNumber(int year, int month, int day) {
    std::tm timeinfo = {};
    timeinfo.tm_year = year - 1900;
    timeinfo.tm_mon  = month - 1;
    timeinfo.tm_mday = day;
    timeinfo.tm_isdst = -1;
    std::mktime(&timeinfo);

    int yday = timeinfo.tm_yday + 1;
    int wday = timeinfo.tm_wday;
    if (wday == 0) wday = 7;
    int week = (yday - wday + 10) / 7;

    if (week < 1) {
        return isoWeekNumber(year - 1, 12, 31);
    }
    if (week > 52) {
        std::tm dec31 = {};
        dec31.tm_year = year - 1900;
        dec31.tm_mon  = 11;
        dec31.tm_mday = 31;
        dec31.tm_isdst = -1;
        std::mktime(&dec31);
        int lastWday = dec31.tm_wday;
        if (lastWday == 0) lastWday = 7;
        if (yday + (7 - wday) > (dec31.tm_yday + 1) && (lastWday < 4 || wday <= 4)) {
            week = 1;
        }
    }

    return week;
}

static int extractWeekFromFilename(const std::string& filePath) {
    fs::path path(filePath);
    std::string filename = path.stem().string();

    std::smatch match;
    if (std::regex_search(filename, match, std::regex(R"((\d{2})[_/](\d{2})[_/](\d{4}))"))) {
        int day = std::stoi(match[1].str());
        int month = std::stoi(match[2].str());
        int year = std::stoi(match[3].str());
        return isoWeekNumber(year, month, day);
    }

    return 0;
}

static void enrichTickets(std::vector<EnrichedTicket>& enriched,
                           const std::vector<RawTicket>& raw,
                           const ReferenceData& ref,
                           const AlarmClassifier& classifier) {
    enriched.clear();
    enriched.reserve(raw.size());

    for (const auto& rawTicket : raw) {
        if (rawTicket.ticketId.empty()) continue;

        EnrichedTicket et;
        et.ticketId = rawTicket.ticketId;
        et.alarmName = rawTicket.alarmName;
        et.edsId = rawTicket.edsId;
        et.edsName = rawTicket.edsName;

        auto edsIt = ref.edsToProvider.find(rawTicket.edsId);
        if (edsIt != ref.edsToProvider.end()) {
            et.provider = edsIt->second;
        } else {
            std::string name = rawTicket.edsName;
            std::transform(name.begin(), name.end(), name.begin(),
                           [](unsigned char c) { return std::toupper(c); });
            if (name.find("BTSCOM") != std::string::npos) et.provider = Provider::BTScom;
            else if (name.find("CIRCET") != std::string::npos) et.provider = Provider::Circet;
            else if (name.find("NOMATIS") != std::string::npos) et.provider = Provider::Nomatis;
            else et.provider = Provider::Unknown;
        }

        classifier.classify(et);

        if (et.provider != Provider::Unknown) {
            if (et.criticality == Criticality::Ignore) {
                et.criticality = Criticality::NonCritical;
            }
            enriched.push_back(std::move(et));
        }
    }
}

static void backupExistingOutput(const std::string& outputPath, int maxBackups) {
    if (!fs::exists(outputPath)) return;

    auto now = std::time(nullptr);
    auto tm = *std::localtime(&now);

    std::ostringstream backupName;
    backupName << std::put_time(&tm, "%Y%m%d_%H%M%S");

    fs::path outPath(outputPath);
    fs::path backupDir = outPath.parent_path() / "backups";
    fs::create_directories(backupDir);

    fs::path backupFile = backupDir / (outPath.stem().string() + "_" + backupName.str() +
                                        outPath.extension().string());
    fs::copy_file(outPath, backupFile, fs::copy_options::overwrite_existing);
    std::cout << "Backed up previous output to: " << backupFile << "\n";

    std::vector<fs::path> backups;
    for (const auto& entry : fs::directory_iterator(backupDir)) {
        if (entry.is_regular_file()) backups.push_back(entry.path());
    }
    std::sort(backups.begin(), backups.end());

    while (static_cast<int>(backups.size()) > maxBackups && maxBackups > 0) {
        fs::remove(backups.front());
        backups.erase(backups.begin());
    }
}

static void printUsage(const char* progName) {
    std::cerr << "Usage: " << progName << " [OPTIONS]\n"
              << "Options:\n"
              << "  --config <file>           JSON config file (auto-detects rf_config.json)\n"
              << "  --input-dir <dir>         Auto-discover weekly files from directory\n"
              << "  --current <file>          Current week raw data (TT en cours...)\n"
              << "  --previous <file>         Previous week raw data\n"
              << "  --reference <file>        Reference file (Data SD_Plan d'ete.xlsx)\n"
              << "  --output <file>           Output Excel path (default: Update_Status_output.xlsx)\n"
              << "  --max-backups <N>         Max backup files to keep (default: 10)\n"
              << "  --backlog-seed-crit <N>   Previous week's Critical Backlog\n"
              << "  --backlog-seed-nc <N>     Previous week's NonCritical Backlog\n"
              << "  --in-seed-crit <N>        Previous week's Critical IN\n"
              << "  --in-seed-nc <N>          Previous week's NonCritical IN\n"
              << "  --help, -h                Show this help\n";
}

int main(int argc, char* argv[]) {
    try {
        CliOptions opts = parseArgs(argc, argv);

        if (opts.showHelp) {
            printUsage(argv[0]);
            return 0;
        }

        fs::path configPath = findConfigFile(opts.configFile, argv[0]);
        loadConfig(opts, configPath);

        if (!opts.inputDir.empty() && opts.currentFile.empty()) {
            auto [prev, curr] = autoDiscoverFiles(opts.inputDir);
            opts.previousFile = prev;
            opts.currentFile = curr;
        }

        if (opts.currentFile.empty() || opts.previousFile.empty() || opts.referenceFile.empty()) {
            std::cerr << "Error: --current, --previous, and --reference are required\n"
                      << "       (or use --input-dir for automatic file discovery)\n";
            printUsage(argv[0]);
            return 1;
        }

        std::cout << "=== Loading Reference Data ===\n";
        ReferenceParser refParser;
        ReferenceData ref = refParser.parseFile(opts.referenceFile);

        int weekNumber = extractWeekFromFilename(opts.currentFile);
        if (weekNumber == 0) weekNumber = extractWeekFromFilename(opts.previousFile) + 1;
        std::cout << "Week number: " << weekNumber << "\n";

        std::cout << "\n=== Parsing Raw Data ===\n";
        RawDataParser rawParser;

        std::cout << "Current week: ";
        auto currentRaw = rawParser.parseFile(opts.currentFile);
        std::cout << "Previous week: ";
        auto previousRaw = rawParser.parseFile(opts.previousFile);

        std::cout << "\n=== Deduplicating ===\n";
        DiffEngine diffEngine;
        currentRaw = diffEngine.deduplicateTickets(currentRaw);
        previousRaw = diffEngine.deduplicateTickets(previousRaw);

        std::cout << "\n=== Enriching Tickets ===\n";
        AlarmClassifier classifier;

        std::vector<EnrichedTicket> currentEnriched, previousEnriched;
        enrichTickets(currentEnriched, currentRaw, ref, classifier);
        enrichTickets(previousEnriched, previousRaw, ref, classifier);

    std::cout << "Current week valid tickets: " << currentEnriched.size() << "\n";
    std::cout << "Previous week valid tickets: " << previousEnriched.size() << "\n";

        std::cout << "\n=== Computing Diff ===\n";
        auto diff = diffEngine.computeDiff(currentRaw, previousRaw);
        std::cout << "Added: " << diff.addedIds.size() << ", Solved: " << diff.solvedIds.size() << "\n";

        std::cout << "\n=== Aggregating Stats ===\n";
        Aggregator aggregator;
        Aggregator::CumulativeSeeds seeds;
        seeds.backlogCrit = opts.backlogSeedCrit;
        seeds.backlogNonCrit = opts.backlogSeedNonCrit;
        seeds.inPrevCrit = opts.inSeedCrit;
        seeds.inPrevNonCrit = opts.inSeedNonCrit;
        auto output = aggregator.aggregate(weekNumber, currentEnriched, previousEnriched, diff, seeds);

        std::cout << "TMC Radio — Crit: Backlog=" << output.tmcRadio.criticalBacklog
                  << " IN=" << output.tmcRadio.criticalAdded
                  << " Out=" << output.tmcRadio.criticalSolved
                  << " | NonCrit: Backlog=" << output.tmcRadio.nonCriticalBacklog
                  << " IN=" << output.tmcRadio.nonCriticalAdded
                  << " Out=" << output.tmcRadio.nonCriticalSolved << "\n";
        std::cout << "Presta — Crit: Backlog=" << output.presta.criticalBacklog
                  << " IN=" << output.presta.criticalAdded
                  << " Out=" << output.presta.criticalSolved
                  << " | NonCrit: Backlog=" << output.presta.nonCriticalBacklog
                  << " IN=" << output.presta.nonCriticalAdded
                  << " Out=" << output.presta.nonCriticalSolved << "\n";
        std::cout << "BTScom — Crit: Backlog=" << output.btscom.criticalBacklog
                  << " IN=" << output.btscom.criticalAdded
                  << " Out=" << output.btscom.criticalSolved
                  << " | NonCrit: Backlog=" << output.btscom.nonCriticalBacklog
                  << " IN=" << output.btscom.nonCriticalAdded
                  << " Out=" << output.btscom.nonCriticalSolved << "\n";
        std::cout << "Nomatis — Crit: Backlog=" << output.nomatis.criticalBacklog
                  << " IN=" << output.nomatis.criticalAdded
                  << " Out=" << output.nomatis.criticalSolved
                  << " | NonCrit: Backlog=" << output.nomatis.nonCriticalBacklog
                  << " IN=" << output.nomatis.nonCriticalAdded
                  << " Out=" << output.nomatis.nonCriticalSolved << "\n";
        std::cout << "Circet — Crit: Backlog=" << output.circet.criticalBacklog
                  << " IN=" << output.circet.criticalAdded
                  << " Out=" << output.circet.criticalSolved
                  << " | NonCrit: Backlog=" << output.circet.nonCriticalBacklog
                  << " IN=" << output.circet.nonCriticalAdded
                  << " Out=" << output.circet.nonCriticalSolved << "\n";

        std::cout << "\n=== Writing Output ===\n";
        backupExistingOutput(opts.outputFile, opts.maxBackups);

        ExcelWriter writer;
        writer.write(output, opts.outputFile);

        std::cout << "\nDone.\n";
        return 0;

    } catch (const std::exception& e) {
        std::cerr << "Error: " << e.what() << "\n";
        return 1;
    }
}
