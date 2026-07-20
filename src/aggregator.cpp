#include "aggregator.h"
#include <algorithm>

static Provider getProvider(const EnrichedTicket& t) { return t.provider; }

Aggregator::Counts Aggregator::countTickets(const std::vector<EnrichedTicket>& tickets,
                                               Provider provider) {
    Counts c;
    for (const auto& t : tickets) {
        if (getProvider(t) != provider) continue;
        if (t.criticality == Criticality::Critical) c.critical++;
        else if (t.criticality == Criticality::NonCritical) c.nonCritical++;
    }
    return c;
}

Aggregator::Counts Aggregator::countTicketsInSet(const std::vector<EnrichedTicket>& tickets,
                                                    Provider provider,
                                                    const std::unordered_set<std::string>& idSet) {
    Counts c;
    for (const auto& t : tickets) {
        if (getProvider(t) != provider) continue;
        if (!idSet.count(t.ticketId)) continue;
        if (t.criticality == Criticality::Critical) c.critical++;
        else if (t.criticality == Criticality::NonCritical) c.nonCritical++;
    }
    return c;
}

static void fillTable(OutputTables::ProviderTable& table,
                       const Aggregator::Counts& current,
                       const Aggregator::Counts& previous,
                       const Aggregator::Counts& added,
                       const Aggregator::Counts& solved) {
    table.criticalBacklog = current.critical;
    table.criticalAdded = added.critical;
    table.criticalSolved = solved.critical;
    table.nonCriticalBacklog = current.nonCritical;
    table.nonCriticalAdded = added.nonCritical;
    table.nonCriticalSolved = solved.nonCritical;
}

static bool isPrestaProvider(Provider p) {
    return p == Provider::BTScom || p == Provider::Nomatis || p == Provider::Circet;
}

static OutputTables::ProviderTable combinePresta(const OutputTables::ProviderTable& a,
                                                   const OutputTables::ProviderTable& b,
                                                   const OutputTables::ProviderTable& c) {
    OutputTables::ProviderTable result;
    result.criticalSolved = a.criticalSolved + b.criticalSolved + c.criticalSolved;
    result.criticalBacklog = a.criticalBacklog + b.criticalBacklog + c.criticalBacklog;
    result.criticalAdded = a.criticalAdded + b.criticalAdded + c.criticalAdded;
    result.nonCriticalSolved = a.nonCriticalSolved + b.nonCriticalSolved + c.nonCriticalSolved;
    result.nonCriticalBacklog = a.nonCriticalBacklog + b.nonCriticalBacklog + c.nonCriticalBacklog;
    result.nonCriticalAdded = a.nonCriticalAdded + b.nonCriticalAdded + c.nonCriticalAdded;
    return result;
}

OutputTables Aggregator::aggregate(int weekNumber,
                                     const std::vector<EnrichedTicket>& currentWeek,
                                     const std::vector<EnrichedTicket>& previousWeek,
                                     const DiffResult& diff,
                                     const CumulativeSeeds& seeds) {
    OutputTables out;
    out.weekNumber = weekNumber;

    auto currentTmc = countTickets(currentWeek, Provider::TMCRadio);
    auto addedTmc = countTicketsInSet(currentWeek, Provider::TMCRadio, diff.addedIds);
    auto solvedTmc = countTicketsInSet(previousWeek, Provider::TMCRadio, diff.solvedIds);
    fillTable(out.tmcRadio, currentTmc, {}, addedTmc, solvedTmc);
    out.tmcRadio.name = "TMC-Radio";

    auto currentBtscom = countTickets(currentWeek, Provider::BTScom);
    auto addedBtscom = countTicketsInSet(currentWeek, Provider::BTScom, diff.addedIds);
    auto solvedBtscom = countTicketsInSet(previousWeek, Provider::BTScom, diff.solvedIds);
    fillTable(out.btscom, currentBtscom, {}, addedBtscom, solvedBtscom);
    out.btscom.name = "BTScom";

    auto currentNomatis = countTickets(currentWeek, Provider::Nomatis);
    auto addedNomatis = countTicketsInSet(currentWeek, Provider::Nomatis, diff.addedIds);
    auto solvedNomatis = countTicketsInSet(previousWeek, Provider::Nomatis, diff.solvedIds);
    fillTable(out.nomatis, currentNomatis, {}, addedNomatis, solvedNomatis);
    out.nomatis.name = "Nomatis";

    auto currentCircet = countTickets(currentWeek, Provider::Circet);
    auto addedCircet = countTicketsInSet(currentWeek, Provider::Circet, diff.addedIds);
    auto solvedCircet = countTicketsInSet(previousWeek, Provider::Circet, diff.solvedIds);
    fillTable(out.circet, currentCircet, {}, addedCircet, solvedCircet);
    out.circet.name = "Circet";

    out.presta = combinePresta(out.btscom, out.nomatis, out.circet);
    out.presta.name = "Presta";

    if (seeds.backlogCrit >= 0 && seeds.inPrevCrit >= 0) {
        out.presta.criticalBacklog = seeds.backlogCrit + seeds.inPrevCrit - out.presta.criticalSolved;
    }
    if (seeds.backlogNonCrit >= 0 && seeds.inPrevNonCrit >= 0) {
        out.presta.nonCriticalBacklog = seeds.backlogNonCrit + seeds.inPrevNonCrit - out.presta.nonCriticalSolved;
    }

    return out;
}
