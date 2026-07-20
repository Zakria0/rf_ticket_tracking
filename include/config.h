#ifndef RF_TICKET_TRACKING_CONFIG_H
#define RF_TICKET_TRACKING_CONFIG_H

#include "types.h"
#include <string>
#include <unordered_map>
#include <vector>

namespace config {

inline const std::unordered_map<int, Provider> EDS_TO_PROVIDER = {
    {504119, Provider::BTScom},
    {504142, Provider::Nomatis},
    {504127, Provider::Circet},
    {504022, Provider::TMCRadio},
};

inline const std::unordered_map<Provider, std::string> PROVIDER_NAMES = {
    {Provider::BTScom, "BTScom"},
    {Provider::Nomatis, "Nomatis"},
    {Provider::Circet, "Circet"},
    {Provider::TMCRadio, "TMC-Radio"},
};

struct AlarmEntry {
    std::string alarmName;
    std::string shortKeyPhrase;
    std::vector<std::string> keywords;
    Criticality criticality;
};

inline const std::vector<AlarmEntry> PRESTA_ALARMS = {
    {"RF Unit VSWR Threshold Crossed", "RF Unit VSWR Threshold",
     {"VSWR", "RF Unit VSWR", "VSWR Threshold", "Return Loss", "Antenna Mismatch"},
     Criticality::Critical},
    {"Cell RX Channel Interference Noise Power Unbalanced",
     "RX Channel Interference Noise Power Unbalanced",
     {"Interference Noise Power", "RX Channel Interference", "Noise Power Unbalance",
      "RTWP Unbalance", "Cell RX Channel"},
     Criticality::Critical},
    {"ALD Maintenance Link Failure", "ALD Maintenance Link Failure",
     {"ALD", "Maintenance Link Failure", "Antenna Line Device", "RET Link", "Link Failure"},
     Criticality::Critical},
    {"RF Unit External Power Supply Insufficient", "RF Unit External Power Supply",
     {"External Power Supply", "RF Unit Power", "Power Insufficient", "DC Power Fault",
      "Power Supply"},
     Criticality::Critical},
    {"RF Unit RX Channel RTWP/RSSI Unbalanced",
     "RF Unit RX Channel RTWP/RSSI Unbalanced",
     {"RTWP Unbalanced", "RSSI Unbalanced", "RX Channel Unbalanced", "RF Unit RX",
      "RTWP/RSSI"},
     Criticality::Critical},
    {"RF Unit TX Channel Gain Out of Range", "RF Unit TX Channel Gain",
     {"TX Gain", "Gain Out of Range", "TX Channel", "RF Unit TX", "Gain Range"},
     Criticality::Critical},
    {"Board Temperature Unacceptable", "Board Temperature Unacceptable",
     {"Board Temperature", "Board Overheating", "Temperature High", "Board Temp",
      "Temperature Unacceptable"},
     Criticality::Critical},
    {"RF Unit Temperature Unacceptable", "RF Unit Temperature Unacceptable",
     {"RF Unit Temperature", "RRU Temperature", "RF Overheating", "Temperature High",
      "Temperature Unacceptable"},
     Criticality::Critical},
    {"MAC Excessive Frame Error Rate", "MAC Excessive Frame Error Rate",
     {"MAC", "Frame Error Rate", "FER", "Excessive Errors", "MAC Frame Error"},
     Criticality::Critical},
    {"RF Unit RX Channel RTWP/RSSI Too Low", "RF Unit RX Channel RTWP/RSSI Too Low",
     {"RTWP Too Low", "RSSI Too Low", "RX Channel Low", "RF Unit RX Low", "RTWP/RSSI Low"},
     Criticality::Critical},
    {"Carrier No Traffic", "Carrier No Traffic",
     {"No Traffic", "Carrier Traffic", "Zero Traffic", "Cell No Traffic", "Carrier No Traffic"},
     Criticality::Critical},
    {"RF Unit Hardware Fault", "RF Unit Hardware Fault",
     {"RF Unit Fault", "Hardware Fault", "RRU Fault", "RF HW Fault", "RF Unit HW"},
     Criticality::Critical},
    {"Cell RX Channel Interference Noise Power Unbalance",
     "RX Channel Interference Noise Power Unbalance",
     {"Interference Noise Power", "RX Channel Interference", "Noise Power Unbalance",
      "RTWP Unbalance", "Cell RX Channel"},
     Criticality::Critical},
    {"Cell Output Power too Low", "Cell Output Power too Low",
     {"Output Power Low", "TX Power Low", "Cell Power Low", "Low Power", "Output Power"},
     Criticality::Critical},
    {"IP PM Excessive Packet Loss Rate", "IP PM Excessive Packet Loss Rate",
     {"Packet Loss", "IP PM", "Excessive Packet Loss", "Packet Loss Rate", "IP Packet Loss"},
     Criticality::Critical},
};

inline const std::vector<AlarmEntry> TMC_ALARMS_CRITIQUE = {
    {"Automatic Certificate Update Failed", "Automatic Certificate Update Failed",
     {"Certificate Update", "Certificate Failed", "Auto Certificate", "Cert Update Failure",
      "Certificate"},
     Criticality::Critical},
    {"Carrier Configuration Error", "Carrier Configuration Error",
     {"Carrier Configuration", "Configuration Error", "Carrier Error", "Carrier Config"},
     Criticality::Critical},
    {"License Data Loss", "License Data Loss",
     {"License Data", "License Loss", "License Corrupt", "License Data Loss"},
     Criticality::Critical},
    {"License on Trial", "License on Trial",
     {"Trial License", "License Trial", "Temporary License", "License on Trial"},
     Criticality::Critical},
    {"No License Running in System", "No License Running in System",
     {"No License", "License Missing", "System License", "No License Running"},
     Criticality::Critical},
    {"S1 Interface Fault", "S1 Interface Fault",
     {"S1 Interface", "S1 Fault", "Interface Fault", "S1 Interface Fault"},
     Criticality::Critical},
    {"System Dynamic Traffic Exceeding Licensed Limit",
     "System Dynamic Traffic Exceeding Licensed Limit",
     {"Traffic Exceeding", "Licensed Limit", "License Limit", "Dynamic Traffic",
      "Traffic Exceeding Licensed Limit"},
     Criticality::Critical},
    {"User Plane Fault", "User Plane Fault",
     {"User Plane", "UP Fault", "User Plane Failure", "User Plane Fault"},
     Criticality::Critical},
};

inline const std::vector<AlarmEntry> TMC_ALARMS_NON_CRITIQUE = {
    {"Board Configuration Inconsistent with Resource Group Configuration",
     "Board Configuration Inconsistent Resource Group",
     {"Board Configuration", "Resource Group Configuration", "Configuration Inconsistent",
      "Config Mismatch", "Resource Group"},
     Criticality::NonCritical},
    {"Board Type and Configuration Mismatch", "Board Type and Configuration Mismatch",
     {"Board Type Mismatch", "Configuration Mismatch", "Board Config", "Type Mismatch",
      "Board Type"},
     Criticality::NonCritical},
    {"Certificate Invalid", "Certificate Invalid",
     {"Certificate Invalid", "Invalid Certificate", "Cert Invalid", "Certificate Error"},
     Criticality::NonCritical},
    {"Configuration Failure", "Configuration Failure",
     {"Configuration Failure", "Config Failure", "Configuration Error", "Config Fault"},
     Criticality::NonCritical},
    {"External Clock Reference Not Configured", "External Clock Reference Not Configured",
     {"Clock Reference", "External Clock", "Clock Not Configured", "Sync Reference",
      "Clock Reference Missing"},
     Criticality::NonCritical},
    {"Logical Object Binding Error", "Logical Object Binding Error",
     {"Logical Object", "Binding Error", "Object Binding", "Logical Binding"},
     Criticality::NonCritical},
    {"Remote Maintenance Link Running Data and Configuration Mismatch",
     "Remote Maintenance Link Configuration Mismatch",
     {"Remote Maintenance Link", "Running Data Mismatch", "Configuration Mismatch", "RML",
      "Maintenance Link"},
     Criticality::NonCritical},
    {"System Clock Failure", "System Clock Failure",
     {"System Clock", "Clock Failure", "Clock Fault", "System Clock Failure"},
     Criticality::NonCritical},
};

} // namespace config
#endif
