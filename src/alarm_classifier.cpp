#include "alarm_classifier.h"
#include "config.h"
#include <algorithm>
#include <cctype>

void AlarmClassifier::classify(EnrichedTicket& ticket) const {
    std::string normalized = normalizeForMatching(ticket.alarmName);
    if (normalized.empty()) {
        ticket.criticality = Criticality::Ignore;
        return;
    }

    auto matchEntry = [&](const config::AlarmEntry& entry) -> bool {
        std::string phrase = entry.shortKeyPhrase;
        std::transform(phrase.begin(), phrase.end(), phrase.begin(),
                       [](unsigned char c) { return std::toupper(c); });
        return normalized.find(phrase) != std::string::npos;
    };

    for (const auto& entry : config::PRESTA_ALARMS) {
        if (matchEntry(entry)) {
            ticket.criticality = Criticality::Critical;
            ticket.matchedAlarmName = entry.alarmName;
            return;
        }
    }

    for (const auto& entry : config::TMC_ALARMS_CRITIQUE) {
        if (matchEntry(entry)) {
            ticket.criticality = Criticality::Critical;
            ticket.matchedAlarmName = entry.alarmName;
            return;
        }
    }

    for (const auto& entry : config::TMC_ALARMS_NON_CRITIQUE) {
        if (matchEntry(entry)) {
            ticket.criticality = Criticality::NonCritical;
            ticket.matchedAlarmName = entry.alarmName;
            return;
        }
    }

    ticket.criticality = Criticality::Ignore;
}

std::string AlarmClassifier::normalizeForMatching(const std::string& text) {
    std::string result = text;
    std::transform(result.begin(), result.end(), result.begin(),
                   [](unsigned char c) { return std::toupper(c); });
    return result;
}
