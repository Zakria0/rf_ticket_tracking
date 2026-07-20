#ifndef RF_TICKET_TRACKING_NORMALIZER_H
#define RF_TICKET_TRACKING_NORMALIZER_H

#include <string>
#include <unordered_map>

class SiteNormalizer {
public:
    std::string normalize(const std::string& siteName) const;

    void buildCache(const std::unordered_map<std::string, std::string>& vipToPlanEte);

    std::string lookupPlanEteSite(const std::string& normalizedVipSite) const;

private:
    std::unordered_map<std::string, std::string> m_vipToPlanEte;
};

#endif
