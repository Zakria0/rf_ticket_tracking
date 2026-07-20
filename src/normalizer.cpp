#include "normalizer.h"
#include <algorithm>
#include <cctype>
#include <cstdlib>
#include <regex>

std::string SiteNormalizer::normalize(const std::string& siteName) const {
    if (siteName.empty()) return "";

    std::string s = siteName;

    std::string upper;
    upper.reserve(s.size());
    for (char c : s) upper += static_cast<char>(std::toupper(static_cast<unsigned char>(c)));
    s = upper;

    s = std::regex_replace(s, std::regex(R"(_BTS_\d+)"), "");
    s = std::regex_replace(s, std::regex(R"(_OT\d+)"), "");
    s = std::regex_replace(s, std::regex(R"(_OT$)"), "");
    s.erase(std::remove(s.begin(), s.end(), '-'), s.end());
    s.erase(std::remove(s.begin(), s.end(), '_'), s.end());

    auto start = std::find_if_not(s.begin(), s.end(), [](unsigned char c) { return std::isspace(c); });
    auto end = std::find_if_not(s.rbegin(), s.rend(), [](unsigned char c) { return std::isspace(c); }).base();
    s = (start < end) ? std::string(start, end) : std::string();

    if (s.size() >= 4) {
        std::string numericPart = s.substr(3);
        if (numericPart.size() >= 2 && numericPart[0] == '0') {
            bool allDigits = true;
            for (char c : numericPart) {
                if (!std::isdigit(static_cast<unsigned char>(c))) { allDigits = false; break; }
            }
            if (allDigits && numericPart.size() >= 2) {
                std::string withoutLeadingZero = numericPart.substr(1);
                s = s.substr(0, 3) + withoutLeadingZero;
            }
        }
    }

    return s;
}

void SiteNormalizer::buildCache(const std::unordered_map<std::string, std::string>& vipToPlanEte) {
    m_vipToPlanEte = vipToPlanEte;
}

std::string SiteNormalizer::lookupPlanEteSite(const std::string& normalizedVipSite) const {
    auto it = m_vipToPlanEte.find(normalizedVipSite);
    if (it != m_vipToPlanEte.end()) return it->second;
    return "";
}
