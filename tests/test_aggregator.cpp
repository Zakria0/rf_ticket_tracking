#include "aggregator.h"
#include <gtest/gtest.h>

static EnrichedTicket makeEnriched(const std::string& id, const std::string& teamName,
                                     bool isOrange = false, bool isCritical = false) {
    EnrichedTicket t;
    t.ticketId = id;
    t.stationName = "Station-" + id;
    t.teamId = 1;
    t.typeId = 1;
    t.teamName = teamName;
    t.typeName = "RF Issue";
    t.isCritical = isCritical;
    t.isOrangeRemoteTeam = isOrange;
    t.createdDate = "2026-06-01";
    return t;
}

static DiffResult makeDiff(const std::vector<std::string>& added, const std::vector<std::string>& solved) {
    DiffResult d;
    for (const auto& id : added) d.addedIds.insert(id);
    for (const auto& id : solved) d.solvedIds.insert(id);
    return d;
}

TEST(Aggregator, EmptyInput) {
    Aggregator agg;
    AggregationInput input;
    auto result = agg.aggregateByTeam(input, [](const EnrichedTicket&) { return true; });
    EXPECT_TRUE(result.empty());
}

TEST(Aggregator, BasicGroupingByTeam) {
    Aggregator agg;
    AggregationInput input;
    input.currentWeek = {
        makeEnriched("T001", "SubCo-A"),
        makeEnriched("T002", "SubCo-A"),
        makeEnriched("T003", "SubCo-B"),
    };
    input.previousWeek = {};
    input.currentDiff = makeDiff({"T001", "T002", "T003"}, {});

    auto result = agg.aggregateByTeam(input, [](const EnrichedTicket& t) { return !t.isOrangeRemoteTeam; });

    ASSERT_EQ(result.size(), 2);
    // Sorted by name
    EXPECT_EQ(result[0].groupName, "SubCo-A");
    EXPECT_EQ(result[0].totalThisWeek, 2);
    EXPECT_EQ(result[0].addedThisWeek, 2);
    EXPECT_EQ(result[1].groupName, "SubCo-B");
    EXPECT_EQ(result[1].totalThisWeek, 1);
    EXPECT_EQ(result[1].addedThisWeek, 1);
}

TEST(Aggregator, SolvedTicketsCount) {
    Aggregator agg;
    AggregationInput input;
    input.currentWeek = {makeEnriched("T001", "SubCo-A")};
    input.previousWeek = {
        makeEnriched("T001", "SubCo-A"),
        makeEnriched("T002", "SubCo-A"),
    };
    input.currentDiff = makeDiff({}, {"T002"});

    auto result = agg.aggregateByTeam(input, [](const EnrichedTicket& t) { return !t.isOrangeRemoteTeam; });

    ASSERT_EQ(result.size(), 1);
    EXPECT_EQ(result[0].totalThisWeek, 1);
    EXPECT_EQ(result[0].solvedThisWeek, 1);
    EXPECT_EQ(result[0].totalLastWeek, 2);
}

TEST(Aggregator, CriticalOpenCount) {
    Aggregator agg;
    AggregationInput input;
    input.currentWeek = {
        makeEnriched("T001", "SubCo-A", false, true),
        makeEnriched("T002", "SubCo-A", false, false),
        makeEnriched("T003", "SubCo-A", false, true),
    };
    input.previousWeek = {};
    input.currentDiff = makeDiff({"T001", "T002", "T003"}, {});

    auto result = agg.aggregateByTeam(input, [](const EnrichedTicket& t) { return !t.isOrangeRemoteTeam; });

    ASSERT_EQ(result.size(), 1);
    EXPECT_EQ(result[0].criticalOpen, 2);
}

TEST(Aggregator, FilterExcludesNonMatching) {
    Aggregator agg;
    AggregationInput input;
    input.currentWeek = {
        makeEnriched("T001", "SubCo-A", false),
        makeEnriched("T002", "Orange-Team", true),
    };
    input.previousWeek = {};
    input.currentDiff = makeDiff({"T001", "T002"}, {});

    auto subResult = agg.aggregateByTeam(input, [](const EnrichedTicket& t) { return !t.isOrangeRemoteTeam; });
    ASSERT_EQ(subResult.size(), 1);
    EXPECT_EQ(subResult[0].groupName, "SubCo-A");
    EXPECT_EQ(subResult[0].totalThisWeek, 1);

    auto orangeResult = agg.aggregateByTeam(input, [](const EnrichedTicket& t) { return t.isOrangeRemoteTeam; });
    ASSERT_EQ(orangeResult.size(), 1);
    EXPECT_EQ(orangeResult[0].groupName, "Orange-Team");
    EXPECT_EQ(orangeResult[0].totalThisWeek, 1);
}

TEST(Aggregator, CombinedAggregation) {
    Aggregator agg;
    AggregationInput input;
    input.currentWeek = {
        makeEnriched("T001", "Orange-Team-A", true),
        makeEnriched("T002", "Orange-Team-B", true),
        makeEnriched("T003", "SubCo-A", false),
    };
    input.previousWeek = {};
    input.currentDiff = makeDiff({"T001", "T002", "T003"}, {});

    auto result = agg.aggregateCombined(input,
        [](const EnrichedTicket& t) { return t.isOrangeRemoteTeam; },
        "Orange Remote Team");

    ASSERT_EQ(result.size(), 1);
    EXPECT_EQ(result[0].groupName, "Orange Remote Team");
    EXPECT_EQ(result[0].totalThisWeek, 2);
}

TEST(Aggregator, MissingBeforePreviousWeek) {
    Aggregator agg;
    AggregationInput input;
    input.currentWeek = {makeEnriched("T001", "SubCo-A")};
    input.previousWeek = {makeEnriched("T001", "SubCo-A")};
    input.currentDiff = makeDiff({}, {});
    // No previousDiff set

    auto result = agg.aggregateByTeam(input, [](const EnrichedTicket& t) { return !t.isOrangeRemoteTeam; });

    ASSERT_EQ(result.size(), 1);
    EXPECT_EQ(result[0].addedLastWeek, -1);
    EXPECT_EQ(result[0].solvedLastWeek, -1);
}

TEST(Aggregator, WithBeforePreviousWeek) {
    Aggregator agg;
    AggregationInput input;

    input.currentWeek = {
        makeEnriched("T001", "SubCo-A"),
    };
    input.previousWeek = {
        makeEnriched("T001", "SubCo-A"),
        makeEnriched("T002", "SubCo-A"),
    };
    input.beforePreviousWeek = {
        makeEnriched("T001", "SubCo-A"),
        makeEnriched("T003", "SubCo-A"),
    };

    input.currentDiff = makeDiff({}, {"T002"});
    input.previousDiff = makeDiff({"T002"}, {"T003"});

    auto result = agg.aggregateByTeam(input, [](const EnrichedTicket& t) { return !t.isOrangeRemoteTeam; });

    ASSERT_EQ(result.size(), 1);
    EXPECT_EQ(result[0].totalThisWeek, 1);
    EXPECT_EQ(result[0].solvedThisWeek, 1);
    EXPECT_EQ(result[0].totalLastWeek, 2);
    EXPECT_EQ(result[0].addedLastWeek, 1);
    EXPECT_EQ(result[0].solvedLastWeek, 1);
}

TEST(Aggregator, SolvedAttributionFromPreviousWeek) {
    Aggregator agg;
    AggregationInput input;
    input.currentWeek = {makeEnriched("T001", "SubCo-A")};
    input.previousWeek = {
        makeEnriched("T001", "SubCo-A"),
        makeEnriched("T002", "SubCo-A"),
    };
    input.currentDiff = makeDiff({}, {"T002"});

    auto result = agg.aggregateByTeam(input, [](const EnrichedTicket& t) { return !t.isOrangeRemoteTeam; });
    ASSERT_EQ(result.size(), 1);
    EXPECT_EQ(result[0].solvedThisWeek, 1);
}
