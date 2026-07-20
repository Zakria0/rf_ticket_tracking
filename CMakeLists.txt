cmake_minimum_required(VERSION 3.20)
project(RFTicketTracker
    VERSION 2.0.0
    LANGUAGES CXX
    DESCRIPTION "RAN Incident Ticket Tracking — weekly report generator"
)

set(CMAKE_CXX_STANDARD 17)
set(CMAKE_CXX_STANDARD_REQUIRED ON)
set(CMAKE_CXX_EXTENSIONS OFF)

# ── Dependencies ─────────────────────────────────────────────────────────────
include(FetchContent)

# nlohmann/json
FetchContent_Declare(
    json
    GIT_REPOSITORY https://github.com/nlohmann/json.git
    GIT_TAG        v3.11.3
)
set(JSON_BuildTests OFF CACHE INTERNAL "")
FetchContent_MakeAvailable(json)

# OpenXLSX
FetchContent_Declare(
    OpenXLSX
    GIT_REPOSITORY https://github.com/troldal/OpenXLSX.git
    GIT_TAG        v0.3.2
)
set(OPENXLSX_BUILD_TESTS OFF CACHE INTERNAL "")
set(OPENXLSX_BUILD_SAMPLES OFF CACHE INTERNAL "")

FetchContent_GetProperties(OpenXLSX)
if(NOT openxlsx_POPULATED)
    FetchContent_Populate(OpenXLSX)

    file(GLOB_RECURSE OPENXLSX_HEADERS "${openxlsx_SOURCE_DIR}/OpenXLSX/headers/*.hpp")
    foreach(HEADER ${OPENXLSX_HEADERS})
        get_filename_component(HEADER_NAME ${HEADER} NAME)
        if(HEADER_NAME STREQUAL "OpenXLSX.hpp")
            continue()
        endif()
        file(READ ${HEADER} HEADER_CONTENT)
        string(FIND "${HEADER_CONTENT}" "#include <cstdint>" HAS_CSTDINT)
        if(HAS_CSTDINT EQUAL -1)
            file(WRITE ${HEADER} "#include <cstdint>\n${HEADER_CONTENT}")
        endif()
    endforeach()

    add_subdirectory(${openxlsx_SOURCE_DIR}/OpenXLSX ${openxlsx_BINARY_DIR})
endif()

# Google Test
FetchContent_Declare(
    googletest
    GIT_REPOSITORY https://github.com/google/googletest.git
    GIT_TAG        v1.15.2
)
set(INSTALL_GTEST OFF CACHE INTERNAL "")
set(gtest_force_shared_crt ON CACHE INTERNAL "")
FetchContent_MakeAvailable(googletest)

# ── Library (core logic) ─────────────────────────────────────────────────────
set(LIB_SOURCES
    src/parser_raw.cpp
    src/parser_reference.cpp
    src/normalizer.cpp
    src/alarm_classifier.cpp
    src/diff_engine.cpp
    src/aggregator.cpp
    src/excel_writer.cpp
)

set(LIB_HEADERS
    include/types.h
    include/config.h
    include/parser_raw.h
    include/parser_reference.h
    include/normalizer.h
    include/alarm_classifier.h
    include/diff_engine.h
    include/aggregator.h
    include/excel_writer.h
)

add_library(rfticket_core STATIC ${LIB_SOURCES} ${LIB_HEADERS})
target_include_directories(rfticket_core PUBLIC include)
target_include_directories(rfticket_core PRIVATE ${openxlsx_SOURCE_DIR}/OpenXLSX/external/pugixml)
target_link_libraries(rfticket_core PUBLIC OpenXLSX::OpenXLSX nlohmann_json::nlohmann_json)

# ── Main executable ──────────────────────────────────────────────────────────
add_executable(rf_ticket_tracker src/main.cpp)
target_link_libraries(rf_ticket_tracker PRIVATE rfticket_core)

# ── Tests ────────────────────────────────────────────────────────────────────
option(BUILD_TESTS "Build unit tests" OFF)

if(BUILD_TESTS)
    set(TEST_SOURCES
        tests/test_diff_engine.cpp
    )

    add_executable(rf_ticket_tests ${TEST_SOURCES})
    target_link_libraries(rf_ticket_tests PRIVATE rfticket_core GTest::gtest GTest::gtest_main)

    include(GoogleTest)
    gtest_discover_tests(rf_ticket_tests)
endif()
