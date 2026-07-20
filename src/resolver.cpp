#include "resolver.h"
#include <iostream>

std::vector<EnrichedTicket> TicketResolver::enrich(
        const std::vector<Ticket>& tickets,
        const std::unordered_map<int, TeamLookup>& teamLookup,
        const std::unordered_map<int, TicketType>& typeLookup) {

    std::vector<EnrichedTicket> enriched;
    enriched.reserve(tickets.size());

    static const TeamLookup unknownTeam{-1, "", false};
    static const TicketType unknownType{-1, "", false};

    for (const auto& ticket : tickets) {
        EnrichedTicket e;
        e.ticketId = ticket.ticketId;
        e.stationName = ticket.stationName;
        e.teamId = ticket.teamId;
        e.typeId = ticket.typeId;
        e.createdDate = ticket.createdDate;

        auto teamIt = teamLookup.find(ticket.teamId);
        if (teamIt != teamLookup.end()) {
            e.teamName = teamIt->second.teamName;
            e.isOrangeRemoteTeam = teamIt->second.isOrangeRemoteTeam;
        } else {
            e.teamName = "Unknown Team (ID: " + std::to_string(ticket.teamId) + ")";
            e.isOrangeRemoteTeam = false;
            if (ticket.teamId >= 0) {
                std::cerr << "Warning: ticket " << ticket.ticketId
                          << " references unknown team ID " << ticket.teamId << "\n";
            }
        }

        auto typeIt = typeLookup.find(ticket.typeId);
        if (typeIt != typeLookup.end()) {
            e.typeName = typeIt->second.typeName;
            e.isCritical = typeIt->second.isCritical;
        } else {
            e.typeName = "Unknown Type (ID: " + std::to_string(ticket.typeId) + ")";
            e.isCritical = false;
            if (ticket.typeId >= 0) {
                std::cerr << "Warning: ticket " << ticket.ticketId
                          << " references unknown type ID " << ticket.typeId << "\n";
            }
        }

        enriched.push_back(std::move(e));
    }

    return enriched;
}
