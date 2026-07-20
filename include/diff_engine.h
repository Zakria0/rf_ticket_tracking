#ifndef RF_TICKET_TRACKING_DIFF_ENGINE_H
#define RF_TICKET_TRACKING_DIFF_ENGINE_H

#include "types.h"
#include <vector>

class DiffEngine {
public:
    std::vector<RawTicket> deduplicateTickets(const std::vector<RawTicket>& tickets);

    DiffResult computeDiff(const std::vector<RawTicket>& newer,
                           const std::vector<RawTicket>& older);

private:
    static std::string normalizeId(const std::string& ticketId);
};

#endif
