#include "diff_engine.h"
#include <algorithm>
#include <cctype>
#include <iostream>
#include <unordered_set>

std::vector<RawTicket> DiffEngine::deduplicateTickets(const std::vector<RawTicket>& tickets) {
    std::vector<RawTicket> result;
    std::unordered_set<std::string> seenIds;

    for (const auto& ticket : tickets) {
        std::string normalized = normalizeId(ticket.ticketId);
        if (normalized.empty()) continue;

        if (seenIds.count(normalized)) continue;
        seenIds.insert(normalized);
        result.push_back(ticket);
    }

    if (result.size() < tickets.size()) {
        std::cout << "Removed " << (tickets.size() - result.size()) << " duplicate tickets\n";
    }
    return result;
}

DiffResult DiffEngine::computeDiff(const std::vector<RawTicket>& newer,
                                    const std::vector<RawTicket>& older) {
    DiffResult result;

    std::unordered_set<std::string> newerIds;
    std::unordered_set<std::string> olderIds;

    for (const auto& t : newer) newerIds.insert(normalizeId(t.ticketId));
    for (const auto& t : older) olderIds.insert(normalizeId(t.ticketId));

    if (olderIds.empty()) {
        result.addedIds = newerIds;
        return result;
    }

    if (newerIds.empty()) {
        result.solvedIds = olderIds;
        return result;
    }

    for (const auto& id : newerIds) {
        if (!olderIds.count(id)) result.addedIds.insert(id);
    }

    for (const auto& id : olderIds) {
        if (!newerIds.count(id)) result.solvedIds.insert(id);
    }

    return result;
}

std::string DiffEngine::normalizeId(const std::string& ticketId) {
    std::string result = ticketId;
    std::transform(result.begin(), result.end(), result.begin(),
                   [](unsigned char c) { return std::toupper(c); });
    auto start = std::find_if_not(result.begin(), result.end(), [](unsigned char c) { return std::isspace(c); });
    auto end = std::find_if_not(result.rbegin(), result.rend(), [](unsigned char c) { return std::isspace(c); }).base();
    return (start < end) ? std::string(start, end) : std::string();
}
