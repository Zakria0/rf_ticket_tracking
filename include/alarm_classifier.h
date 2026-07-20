#ifndef RF_TICKET_TRACKING_ALARM_CLASSIFIER_H
#define RF_TICKET_TRACKING_ALARM_CLASSIFIER_H

#include "types.h"
#include <string>

class AlarmClassifier {
public:
    void classify(EnrichedTicket& ticket) const;

private:
    static bool containsKeyword(const std::string& text, const std::string& keyword);
    static std::string normalizeForMatching(const std::string& text);
};

#endif
