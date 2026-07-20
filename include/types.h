#ifndef RF_TICKET_TRACKING_TYPES_H
#define RF_TICKET_TRACKING_TYPES_H

#include <cstdint>
#include <optional>
#include <string>
#include <unordered_map>
#include <unordered_set>
#include <vector>

enum class Criticality {
    Critical,
    NonCritical,
    Ignore
};

enum class Provider {
    BTScom,
    Nomatis,
    Circet,
    TMCRadio,
    Unknown
};

struct RawTicket {
    std::string ticketId;
    std::string edsIdStr;
    std::string edsName;
    std::string alarmName;
    int edsId;
};

struct EnrichedTicket {
    std::string ticketId;
    std::string alarmName;
    int edsId;
    std::string edsName;

    Provider provider;
    Criticality criticality;
    std::string matchedAlarmName;
    std::string matchedKeyword;

    bool isVip;
    bool isPlanEte;
};

struct ReferenceData {
    std::unordered_map<int, Provider> edsToProvider;
    std::unordered_set<std::string> vipSites;
    std::unordered_set<std::string> planEteSites;
    std::vector<std::pair<std::string, std::vector<std::string>>> prestaKeywords;
    std::vector<std::pair<std::string, std::vector<std::string>>> tmcCriticalKeywords;
    std::vector<std::pair<std::string, std::vector<std::string>>> tmcNonCriticalKeywords;
};

struct DiffResult {
    std::unordered_set<std::string> addedIds;
    std::unordered_set<std::string> solvedIds;
};

struct ProviderWeeklyStats {
    Provider provider;
    int weekNumber;
    int solved;    // "Out" / "Cleared"
    int backlog;
    int added;     // "IN" / "New"
};

struct OutputTables {
    struct ProviderTable {
        std::string name;
        int criticalSolved;
        int criticalBacklog;
        int criticalAdded;
        int nonCriticalSolved;
        int nonCriticalBacklog;
        int nonCriticalAdded;
    };

    int weekNumber;
    ProviderTable tmcRadio;
    ProviderTable presta;
    ProviderTable btscom;
    ProviderTable nomatis;
    ProviderTable circet;
};

#endif
