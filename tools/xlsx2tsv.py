#!/usr/bin/env python3
"""
Extract and merge Rapport 2 (ticket listing) + Rapport 3 (alarm names) from TT en cours files.
Finds sheets by NAME (not position) to handle varying layouts across files.
Handles old format where Rapport 2/3 don't exist (flat ticket+EDS+alarm in Feuil1).
Usage: python3 xlsx2tsv.py <input.xlsx> [output.tsv]
"""
import sys, zipfile, re, os
from collections import defaultdict

def extract_strings(zf):
    strings = []
    try:
        with zf.open('xl/sharedStrings.xml') as f:
            for match in re.finditer(r'<t[^>]*>([^<]*)</t>', f.read().decode('utf-8')):
                strings.append(match.group(1))
    except:
        pass
    return strings

def get_sheet_map(zf):
    """Return {sheet_name: filename} by reading workbook.xml + rels."""
    sheet_map = {}
    try:
        with zf.open('xl/workbook.xml') as f:
            wb_xml = f.read().decode('utf-8')
        with zf.open('xl/_rels/workbook.xml.rels') as f:
            rels_xml = f.read().decode('utf-8')
    except:
        return sheet_map
    
    rId_to_file = {}
    for rel in re.finditer(r'<Relationship[^>]*/>', rels_xml):
        rId_m = re.search(r'Id="([^"]*)"', rel.group())
        target_m = re.search(r'Target="([^"]*)"', rel.group())
        if rId_m and target_m:
            rId_to_file[rId_m.group(1)] = 'xl/' + target_m.group(1)
    
    for sheet_match in re.finditer(r'<sheet[^>]*/>', wb_xml):
        name_m = re.search(r'name="([^"]*)"', sheet_match.group())
        rId_m = re.search(r'r:id="([^"]*)"', sheet_match.group())
        if name_m and rId_m:
            rId = rId_m.group(1)
            if rId in rId_to_file:
                sheet_map[name_m.group(1)] = rId_to_file[rId]
    
    return sheet_map

def parse_sheet_cells_by_file(zf, filename, strings):
    """Parse cells from a sheet by filename, returning {row: {col_letter: value}}."""
    rows = {}
    try:
        with zf.open(filename) as f:
            xml = f.read().decode('utf-8')
    except:
        return rows
    
    for match in re.finditer(r'<c r="([A-Z]+)(\d+)"[^>]*?t="s"[^>]*?><v>(\d+)</v></c>', xml):
        col, row, val = match.group(1), int(match.group(2)), int(match.group(3))
        if row < 2: continue
        if row not in rows: rows[row] = {}
        rows[row][col] = strings[val] if val < len(strings) else str(val)
    return rows

def find_column_map(rows, target_headers):
    """Find which column letters contain target headers in row 2."""
    col_map = {}
    if 2 in rows:
        for col, val in rows[2].items():
            if val in target_headers:
                col_map[val] = col
    return col_map

def detect_flat_alarm_sheet(rows, strings):
    """Detect old format flat sheet: col A=ticket, col B=numeric EDS, col D=alarm.
    Returns confidence score (higher is better)."""
    score = 0
    sample_rows = 0
    for r, data in rows.items():
        if r <= 1: continue
        a_val = data.get('A', '')
        b_val = data.get('B', '')
        d_val = data.get('D', '')
        
        if not a_val or not d_val: continue
        sample_rows += 1
        if sample_rows > 50: break
        
        # Col A should look like a ticket number (starts with digits, 10+ chars)
        if re.match(r'^\d{4}', a_val):
            score += 1
        
        # Col B should be a numeric EDS ID (like 504127)
        if b_val and re.match(r'^\d{6}$', b_val.strip()):
            score += 2
        
        # Col D should contain alarm keywords
        if d_val and 'RF Unit' in d_val.upper():
            score += 2
    
    return score if sample_rows > 0 else 0

def main():
    if len(sys.argv) < 2:
        print("Usage: xlsx2tsv.py <input.xlsx> [output.tsv]", file=sys.stderr)
        sys.exit(1)
    input_file = sys.argv[1]
    output_file = sys.argv[2] if len(sys.argv) > 2 else os.path.splitext(input_file)[0] + '.tsv'
    
    with zipfile.ZipFile(input_file, 'r') as zf:
        strings = extract_strings(zf)
        sheet_map = get_sheet_map(zf)
        
        print(f"Sheets found: {list(sheet_map.keys())}", file=sys.stderr)
        
        rap2_file = sheet_map.get('Rapport 2')
        rap3_file = sheet_map.get('Rapport 3')
        
        if rap2_file and rap3_file:
            # Standard format: Rapport 2 (tickets) + Rapport 3 (alarms)
            print(f"Standard format: Rapport 2 at {rap2_file}, Rapport 3 at {rap3_file}", file=sys.stderr)
            
            rap2 = parse_sheet_cells_by_file(zf, rap2_file, strings)
            rap3 = parse_sheet_cells_by_file(zf, rap3_file, strings)
            
            print(f"Rapport 2: {len(rap2)} rows, Rapport 3: {len(rap3)} rows", file=sys.stderr)
            
            col_map2 = find_column_map(rap2, {"N° ticket", "Dernier EDS actif", "Nom EDS activé dernier"})
            ticket_col = col_map2.get("N° ticket", "K")
            eds_col = col_map2.get("Dernier EDS actif", "E")
            edsname_col = col_map2.get("Nom EDS activé dernier", "F")
            print(f"Rapport 2 columns: ticket={ticket_col}, eds={eds_col}, edsname={edsname_col}", file=sys.stderr)
            
            # Build Rapport 3: ticket (col A) -> alarm (col J)
            alarm_map = {}
            for r, data in rap3.items():
                ticket = data.get('A', '')
                alarm = data.get('J', '')
                if ticket:
                    alarm_map[ticket] = alarm
            
            print(f"Rapport 3: {len(alarm_map)} unique ticket->alarm mappings", file=sys.stderr)
            
            # Extract from Rapport 2
            seen_tickets = set()
            output_rows = []
            
            for r, data in rap2.items():
                if r == 2: continue
                ticket = data.get(ticket_col, '')
                eds_id = data.get(eds_col, '')
                eds_name = data.get(edsname_col, '')
                
                if not ticket or ticket in seen_tickets:
                    continue
                
                alarm = alarm_map.get(ticket, '')
                seen_tickets.add(ticket)
                output_rows.append([ticket, eds_id, eds_name, alarm])
            
            matched = sum(1 for r in output_rows if r[3])
            print(f"Rapport 2: {len(output_rows)} unique tickets, {matched} with alarm info", file=sys.stderr)
        
        else:
            # Old format: find best flat ticket+EDS+alarm sheet
            print(f"Standard Rapport 2/3 not found. Searching for old format...", file=sys.stderr)
            
            best_rows = None
            best_name = None
            best_score = 0
            for sheet_name, filename in sheet_map.items():
                if '_xlnm' in sheet_name: continue
                rows = parse_sheet_cells_by_file(zf, filename, strings)
                if len(rows) > 100:
                    score = detect_flat_alarm_sheet(rows, strings)
                    print(f"  Sheet '{sheet_name}': {len(rows)} rows, score={score}", file=sys.stderr)
                    if score > best_score:
                        best_score = score
                        best_rows = rows
                        best_name = sheet_name
            
            if best_rows is None:
                print("Error: no suitable sheet found", file=sys.stderr)
                sys.exit(1)
            
            print(f"Old format: using '{best_name}', {len(best_rows)} rows", file=sys.stderr)
            
            output_rows = []
            seen_tickets = set()
            for r, data in best_rows.items():
                if r <= 1: continue
                ticket = data.get('A', '')
                eds_id = data.get('B', '')
                alarm = data.get('D', '')
                
                if not ticket or ticket in seen_tickets:
                    continue
                
                seen_tickets.add(ticket)
                output_rows.append([ticket, eds_id, '', alarm])
        
        # Write TSV
        with open(output_file, 'w', encoding='utf-8') as out:
            out.write("N° ticket\tDernier EDS actif\tNom EDS activé dernier\tAlarm Name\n")
            for row in output_rows:
                out.write('\t'.join(row) + '\n')
    
    print(f"Done: {len(output_rows)} rows -> {output_file}", file=sys.stderr)

if __name__ == '__main__':
    main()
