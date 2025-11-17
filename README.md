System Overview
Your TFAT product is structured into multiple sheets, each with a clear role:
1.	SquadronDashboard → Central hub for all training data.
2.	Flight Sheets (GWB, GWG, GWH, GWI, GWM) → Auto-filtered views for each flight.
3.	Leadership Sheet → Captures everyone not assigned to the five flights.
4.	TFAT % Sheet → Summarizes overdue/missing training counts per flight.
5.	Individual Member Lookup (planned) → Drill-down view for one member’s training due dates.
Sheet-by-Sheet Summary
1. SquadronDashboard
•	Purpose: Categorizes personnel into flights or Leadership.
•	Formula for flight assignment:
excel
=IF(A2="","",IF(D2="","Leadership",
IF(LEFT(D2,3)="GWB","GWB",
IF(LEFT(D2,3)="GWG","GWG",
IF(LEFT(D2,3)="GWH","GWH",
IF(LEFT(D2,3)="GWI","GWI",
IF(LEFT(D2,3)="GWM","GWM",
"Leadership")))))))
2. Flight Sheets (Dynamic Filtering)
•	Purpose: Each sheet auto-filters data for its flight.
•	Formula:
excel
=LET(
  flightName, TEXTAFTER(CELL("filename",A1),"]"),
  data, SquadronDashboard!A2:M248,
  flights, SquadronDashboard!C2:C248,
  valid, ISNUMBER(MATCH(flights, {"GWB","GWG","GWH","GWI","GWM"}, 0)),
  FILTER(data, (flights=flightName) * valid)
)
•	Each sheet is named after its flight (e.g., GWB, GWG), so the formula automatically pulls the right rows.
3. Leadership Sheet
•	Purpose: Shows all personnel not in the five flights.
•	Formula:
excel
=LET(
  data, SquadronDashboard!A2:M248,
  flights, SquadronDashboard!C2:C248,
  validFlights, {"GWB","GWG","GWH","GWI","GWM"},
  isLeadership, ISNA(MATCH(flights, validFlights, 0)),
  filtered, FILTER(data, isLeadership),
  IF(ROWS(filtered)>0, filtered, "")
)
4. TFAT % Sheet
•	Purpose: Counts overdue/missing training per flight.
•	Example for GWB:
excel
=SUMIFS(SquadronDashboard!G2:G180, SquadronDashboard!C2:C180, "GWB") +
SUMIFS(SquadronDashboard!J2:J180, SquadronDashboard!C2:C180, "GWB")
•	Repeat for each flight (GWG, GWH, GWI, GWM).
•	Leadership can be tracked separately with "Leadership" as the criteria.
5. Individual Member Lookup (Planned)
•	Purpose: Drill-down view for one member’s training due dates.
•	Formula (example with dropdown in B1):
excel
=LET(
   training, SquadronDashboard!E2:E248,   -- training names
   dueDates, SquadronDashboard!F2:F248,   -- due dates
   names, SquadronDashboard!B2:B248,      -- member names
   selected, $B$1,
   memberTraining, FILTER(CHOOSE({1,2}, training, dueDates), names=selected),
   IF(ROWS(memberTraining)>0, memberTraining, "No training due")
)
•	Conditional formatting highlights overdue (<TODAY()) or coming due soon (<=TODAY()+30).
 Why This Works
•	Scalable: Adding/removing flights only requires updating the flight list in one formula.
•	Clean: Leadership logic automatically captures everyone outside the flight list.
•	Portable: As long as files stay in the same folder, formulas use relative paths and won’t break.
•	User-friendly: Dropdowns and conditional formatting make it easy for UDMs to see readiness at a glance.

