#ifndef RF_TICKET_TRACKING_RESOLVER_H
#define RF_TICKET_TRACKING_RESOLVER_H

#include "types.h"
#include <vector>

class TicketResolver {
public:
    std::vector<EnrichedTicket> enrich(const std::vector<Ticket>& tickets,
                                       const std::unordered_map<int, TeamLookup>& teamLookup,
                                       const std::unordered_map<int, TicketType>& typeLookup);
};

#endif
