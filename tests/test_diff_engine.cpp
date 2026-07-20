#include "diff_engine.h"
#include <gtest/gtest.h>

static RawTicket makeTicket(const std::string& id, int edsId = 1) {
    RawTicket t;
    t.ticketId = id;
    t.edsIdStr = std::to_string(edsId);
    t.edsName = "Station-" + id;
    t.alarmName = "";
    t.edsId = edsId;
    return t;
}

TEST(DiffEngine, DeduplicateRemovesExactDuplicates) {
    DiffEngine engine;
    std::vector<RawTicket> input = {makeTicket("T001"), makeTicket("T001"), makeTicket("T002")};
    auto result = engine.deduplicateTickets(input);
    EXPECT_EQ(result.size(), 2);
    EXPECT_EQ(result[0].ticketId, "T001");
    EXPECT_EQ(result[1].ticketId, "T002");
}

TEST(DiffEngine, DeduplicateCaseInsensitive) {
    DiffEngine engine;
    std::vector<RawTicket> input = {makeTicket("t001"), makeTicket("T001"), makeTicket("T002")};
    auto result = engine.deduplicateTickets(input);
    EXPECT_EQ(result.size(), 2);
}

TEST(DiffEngine, DeduplicateEmptyInput) {
    DiffEngine engine;
    std::vector<RawTicket> input;
    auto result = engine.deduplicateTickets(input);
    EXPECT_TRUE(result.empty());
}

TEST(DiffEngine, DeduplicateSkipsEmptyIds) {
    DiffEngine engine;
    std::vector<RawTicket> input = {makeTicket(""), makeTicket("T001")};
    auto result = engine.deduplicateTickets(input);
    EXPECT_EQ(result.size(), 1);
    EXPECT_EQ(result[0].ticketId, "T001");
}

TEST(DiffEngine, ComputeDiffAllNew) {
    DiffEngine engine;
    std::vector<RawTicket> newer = {makeTicket("T001"), makeTicket("T002")};
    std::vector<RawTicket> older;
    auto diff = engine.computeDiff(newer, older);
    EXPECT_EQ(diff.addedIds.size(), 2);
    EXPECT_TRUE(diff.solvedIds.empty());
    EXPECT_TRUE(diff.addedIds.count("T001"));
    EXPECT_TRUE(diff.addedIds.count("T002"));
}

TEST(DiffEngine, ComputeDiffAllSolved) {
    DiffEngine engine;
    std::vector<RawTicket> newer;
    std::vector<RawTicket> older = {makeTicket("T001"), makeTicket("T002")};
    auto diff = engine.computeDiff(newer, older);
    EXPECT_TRUE(diff.addedIds.empty());
    EXPECT_EQ(diff.solvedIds.size(), 2);
}

TEST(DiffEngine, ComputeDiffNoChanges) {
    DiffEngine engine;
    std::vector<RawTicket> newer = {makeTicket("T001"), makeTicket("T002")};
    std::vector<RawTicket> older = {makeTicket("T001"), makeTicket("T002")};
    auto diff = engine.computeDiff(newer, older);
    EXPECT_TRUE(diff.addedIds.empty());
    EXPECT_TRUE(diff.solvedIds.empty());
}

TEST(DiffEngine, ComputeDiffMixed) {
    DiffEngine engine;
    std::vector<RawTicket> newer = {makeTicket("T001"), makeTicket("T003")};
    std::vector<RawTicket> older = {makeTicket("T001"), makeTicket("T002")};
    auto diff = engine.computeDiff(newer, older);
    EXPECT_EQ(diff.addedIds.size(), 1);
    EXPECT_TRUE(diff.addedIds.count("T003"));
    EXPECT_EQ(diff.solvedIds.size(), 1);
    EXPECT_TRUE(diff.solvedIds.count("T002"));
}

TEST(DiffEngine, ComputeDiffCaseInsensitive) {
    DiffEngine engine;
    std::vector<RawTicket> newer = {makeTicket("t001")};
    std::vector<RawTicket> older = {makeTicket("T001")};
    auto diff = engine.computeDiff(newer, older);
    EXPECT_TRUE(diff.addedIds.empty());
    EXPECT_TRUE(diff.solvedIds.empty());
}
