#ifndef RF_TICKET_TRACKING_AGGREGATOR_H
#define RF_TICKET_TRACKING_AGGREGATOR_H

#include "types.h"
#include <unordered_map>
#include <vector>

class Aggregator {
public:
    struct Counts {
        int critical = 0;
        int nonCritical = 0;
    };

    struct CumulativeSeeds {
        int backlogCrit = -1;
        int backlogNonCrit = -1;
        int inPrevCrit = -1;
        int inPrevNonCrit = -1;
    };

    OutputTables aggregate(int weekNumber,
                            const std::vector<EnrichedTicket>& currentWeek,
                            const std::vector<EnrichedTicket>& previousWeek,
                            const DiffResult& diff,
                            const CumulativeSeeds& seeds);

private:
    Counts countTickets(const std::vector<EnrichedTicket>& tickets, Provider provider);
    Counts countTicketsInSet(const std::vector<EnrichedTicket>& tickets,
                              Provider provider,
                              const std::unordered_set<std::string>& idSet);
};

#endif
