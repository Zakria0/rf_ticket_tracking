#include "resolver.h"
#include <gtest/gtest.h>

static Ticket makeTicket(const std::string& id, int teamId = 1, int typeId = 1) {
    Ticket t;
    t.ticketId = id;
    t.stationName = "Station-" + id;
    t.teamId = teamId;
    t.typeId = typeId;
    t.createdDate = "2026-06-01";
    return t;
}

TEST(Resolver, AllLookupsResolve) {
    TicketResolver resolver;
    std::vector<Ticket> tickets = {makeTicket("T001", 1, 10)};

    std::unordered_map<int, TeamLookup> teamLookup;
    teamLookup[1] = TeamLookup{1, "SubCo-A", false};

    std::unordered_map<int, TicketType> typeLookup;
    typeLookup[10] = TicketType{10, "RF Issue", true};

    auto result = resolver.enrich(tickets, teamLookup, typeLookup);
    ASSERT_EQ(result.size(), 1);
    EXPECT_EQ(result[0].teamName, "SubCo-A");
    EXPECT_FALSE(result[0].isOrangeRemoteTeam);
    EXPECT_EQ(result[0].typeName, "RF Issue");
    EXPECT_TRUE(result[0].isCritical);
}

TEST(Resolver, UnknownTeamId) {
    TicketResolver resolver;
    std::vector<Ticket> tickets = {makeTicket("T001", 99, 10)};

    std::unordered_map<int, TeamLookup> teamLookup;
    std::unordered_map<int, TicketType> typeLookup;
    typeLookup[10] = TicketType{10, "RF Issue", false};

    auto result = resolver.enrich(tickets, teamLookup, typeLookup);
    ASSERT_EQ(result.size(), 1);
    EXPECT_NE(result[0].teamName.find("Unknown Team"), std::string::npos);
    EXPECT_FALSE(result[0].isOrangeRemoteTeam);
}

TEST(Resolver, UnknownTypeId) {
    TicketResolver resolver;
    std::vector<Ticket> tickets = {makeTicket("T001", 1, 99)};

    std::unordered_map<int, TeamLookup> teamLookup;
    teamLookup[1] = TeamLookup{1, "SubCo-A", false};
    std::unordered_map<int, TicketType> typeLookup;

    auto result = resolver.enrich(tickets, teamLookup, typeLookup);
    ASSERT_EQ(result.size(), 1);
    EXPECT_NE(result[0].typeName.find("Unknown Type"), std::string::npos);
    EXPECT_FALSE(result[0].isCritical);
}

TEST(Resolver, OrangeTeamFlag) {
    TicketResolver resolver;
    std::vector<Ticket> tickets = {makeTicket("T001", 1, 10)};

    std::unordered_map<int, TeamLookup> teamLookup;
    teamLookup[1] = TeamLookup{1, "Orange-Remote", true};

    std::unordered_map<int, TicketType> typeLookup;
    typeLookup[10] = TicketType{10, "Battery", false};

    auto result = resolver.enrich(tickets, teamLookup, typeLookup);
    ASSERT_EQ(result.size(), 1);
    EXPECT_TRUE(result[0].isOrangeRemoteTeam);
}
