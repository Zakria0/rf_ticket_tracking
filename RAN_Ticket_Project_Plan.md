# RAN Incident Tickets — Mini Project Plan & Task Split

**Team:** 2 interns (Person A / Person B) — Orange Maroc
**Context:** Sub-project of the larger self-adaptive RAN / DRL internship
**Goal:** From the weekly ticket Excel export, produce (1) a subcontractor performance table, (2) an Orange remote-team performance table, and (3) charts, comparing this week vs. last week — packaged as a clean HTML report.

---

## 1. Data Model (best guess — confirm once you have file access)

Based on what you described, the Excel file is really **one main sheet + two lookup sheets**:

### 1.1 Main Ticket Sheet
| Field | Notes |
|---|---|
| Ticket number | Unique ID |
| Station name | e.g. Node B / Node A site name |
| Assigned team (ID) | Foreign key into the Team lookup table |
| Ticket type (ID) | Foreign key into the Type lookup table |
| Created date | Probably present — confirm format |
| *(status? solved date?)* | **Not confirmed — see open questions below** |

### 1.2 Team / Assignment Lookup Table
| Field | Notes |
|---|---|
| Team ID | |
| Team name | Subcontractor name, or "Orange remote team" |
| Type | Subcontractor vs. Orange-internal (may need to derive this from the name) |

### 1.3 Ticket Type Lookup Table
| Field | Notes |
|---|---|
| Type ID | |
| Type name | RF issue, battery issue, etc. |
| Critical flag | Critical / Non-critical |

### 1.4 Open questions to resolve once you see the real file
These affect the logic, so flag them for your tutor/the real dataset as soon as you can:
1. **How is "solved" tracked?** Is there a status column (Open/Closed/Solved) or a solved-date column? Or do we have to infer "solved" by noticing a ticket present in last week's export is missing from this week's? ANSWER: I don't know, but I think that it is infered so if it is solved it is going to be missing from this week.
2. **How is "added" defined?** Created-date falling in the current week, or simply "new ticket ID not seen in last week's export"? ANSWER: I also don't know this one, but let's say new ticket ID not seen in last week's export.
3. Do you receive **one file per week** (snapshot) or a running log? This changes whether we diff two files or filter one file by date. ANSWER: One file per week containing all the on going opened tickets.
4. Exact column headers/sheet names (for the parser). ANSWER: I still didn't get to see the file header names, but once I do, I will tell you that.
5. Date format (DD/MM/YYYY vs Excel serial date, etc.). ANSWER: The input file sent by email is going to be an excel file.

**Don't block on these** — build against the assumed model below with a small hand-made sample `.xlsx`, then swap in real headers once confirmed. That swap should only touch the parsing layer, not the logic layer, if we structure the code correctly (see Section 3).

---

## 2. What We're Computing

### Table 1 — Per-Subcontractor Weekly Performance
For each subcontractor: total tickets, tickets added this week, tickets solved this week, and the same three numbers for last week (for comparison).

### Table 2 — Orange Remote Team Performance
Same structure, filtered to tickets assigned to the internal Orange remote team instead of subcontractors.

Both tables share the exact same computation — only the filter (which team group) changes. This means **one aggregation function, called twice with a different filter**, not two separate pieces of logic.

---

## 3. Architecture (the shared contract)

Agree on these structs together before splitting — this is the interface between your two halves of the work.

```cpp
struct Ticket {
    std::string ticketId;
    std::string stationName;
    int teamId;              // FK -> TeamLookup
    int typeId;               // FK -> TicketType
    std::string createdDate;  // format TBD

    // Fields likely needed once confirmed:
    // std::string status;
    // std::string solvedDate;
};

struct TeamLookup {
    int teamId;
    std::string teamName;
    bool isOrangeRemoteTeam;   // false = subcontractor
};

struct TicketType {
    int typeId;
    std::string typeName;
    bool isCritical;
};

struct WeeklyStats {
    std::string groupName;     // subcontractor name or "Orange Remote Team"
    int totalThisWeek;
    int addedThisWeek;
    int solvedThisWeek;
    int totalLastWeek;
    int addedLastWeek;
    int solvedLastWeek;
    int criticalOpen;
};
```

### Pipeline
1. Load the two lookup sheets → `map<int, TeamLookup>`, `map<int, TicketType>`
2. Load this week's tickets and last week's tickets → two `vector<Ticket>`
3. Resolve each ticket's team name + criticality via the lookup maps
4. Compute added/solved (per open question #1–2 above)
5. Group and aggregate into `vector<WeeklyStats>` — once filtered to subcontractors, once filtered to the Orange remote team
6. Write the result out (JSON or CSV) — this is the handoff point between the two of you
7. Render tables + charts from that output into a static HTML report (Chart.js)

---

## 4. Task Split

### Person A — Data & Logic
- Parse the Excel file (recommend **OpenXLSX** library — no Python dependency, straightforward C++ API)
- Load and resolve the two lookup tables
- Build `vector<Ticket>` for this week + last week
- Implement the added/solved diff logic (isolate this in its own function — it's the part most likely to change once the real data format is confirmed)
- Aggregate into `vector<WeeklyStats>`, with a filter parameter to reuse the same function for subcontractors and for the Orange team
- Write output as JSON (e.g. one array of `WeeklyStats` per group) — this file is the deliverable/handoff to Person B
- **Files:** `ticket_parser.h/.cpp`, `aggregator.h/.cpp`, sample output `stats.json`

### Person B — Output & Presentation
- Design the table layout (what columns, in what order, how comparisons are shown — e.g. "42 (+5)")
- Build an HTML template with **Chart.js** (bar chart: this week vs last week, per subcontractor; separate chart for the Orange team)
- Write the function that reads Person A's JSON and writes it into the final static HTML report (no server needed — just generate one self-contained `.html` file)
- Visual styling — Orange brand colors (orange `#FF7900`, black/white), clear section headers, date range in the title
- `main.cpp`: wires parsing → aggregation → rendering, takes file paths as CLI args
- **Files:** `report_renderer.h/.cpp`, `template.html`, `main.cpp`

### Do together, before splitting (~15–20 min)
- Lock in the structs above
- Agree on the JSON handoff format exactly (field names, one file or two)
- Each of you creates a tiny hand-made sample `.xlsx` (5–6 fake rows) matching the assumed structure, so neither of you is blocked waiting for the other or for real data access

---

## 5. Tooling
- **Excel parsing:** [OpenXLSX](https://github.com/troldal/OpenXLSX) (or `xlnt` as a fallback) — both are header/CMake-friendly C++ libraries
- **Charts:** [Chart.js](https://www.chartjs.org/) via CDN inside the generated HTML — zero C++ charting dependency, looks polished, and gives you a head start on the "interface" you mentioned wanting later
- **JSON handoff:** [nlohmann/json](https://github.com/nlohmann/json) — single header, trivial to use for writing/reading the stats file

---

## 6. Suggested Order of Work
1. **Together:** finalize structs + JSON contract, make sample `.xlsx` files (15–20 min)
2. **Parallel:** Person A builds parsing + aggregation against the sample file; Person B builds the HTML/Chart.js template against a hand-written sample JSON (so B doesn't wait on A)
3. **Integrate:** wire A's real JSON output into B's renderer, fix mismatches
4. **Swap in real data** once Excel access is confirmed — only the parsing layer should need changes
5. **Polish:** styling, labels, double-check the critical-tickets numbers since that's what higher-ups will look at first

---

## 7. Definition of Done
- [ ] Program reads a real weekly ticket export
- [ ] Subcontractor table: total / added / solved, this week vs last week
- [ ] Orange remote team table: same metrics
- [ ] Bar charts for both tables, readable at a glance
- [ ] Output is a single shareable file (HTML) that opens correctly outside your dev machine
- [ ] Open questions in Section 1.4 are resolved and reflected in the parser
