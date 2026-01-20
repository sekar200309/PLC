# 🎯 EXCEL FILE IMPLEMENTATION GUIDE

## 📁 File Name: `PLC_Roadmap_Tracker.xlsx`

---

## 🏗️ WORKBOOK STRUCTURE

### **Sheet Order:**
1. Dashboard
2. Phase_Tracker
3. Skill_Matrix
4. Project_Log
5. Resources
6. Capstone
7. Calculations (Hidden)

---

## 📊 SHEET 1: DASHBOARD

### **Cell Layout & Formulas:**

```
A1: "🧭 PLC ROADMAP TRACKER" (Merge A1:H1, Font: 24pt Bold, Fill: Dark Blue, Text:  White)
A2: "Software Engineer → PLC Engineer Transformation" (Merge A2:H2, Font: 14pt, Fill: Light Blue)

A4: "📅 START DATE:"
B4: [Date Picker] =TODAY() (or manual entry)

D4: "🎯 TARGET END DATE:"
E4: =B4+84 (12 weeks = 84 days)

G4: "⏰ DAYS REMAINING:"
H4: =E4-TODAY()
     [Conditional Format:  <0 = RED, 0-14 = YELLOW, >14 = GREEN]

A6: "📊 OVERALL PROGRESS"
B6: =COUNTIF(Phase_Tracker!D: D,"✓")/COUNTA(Phase_Tracker!D:D)*100 & "%"
     [Number Format: 0.0%, Font: 18pt Bold]
     [Conditional:  <25% RED, 25-75% YELLOW, >75% GREEN]

A8: "PHASE COMPLETION SUMMARY"
A9: "Phase" | B9: "Name" | C9: "Progress %" | D9: "Status" | E9: "Week"

A10: "0" | B10: "Mindset Shift" | C10: =COUNTIFS(Phase_Tracker!A:A,0,Phase_Tracker!D:D,"✓")/COUNTIF(Phase_Tracker!A:A,0)*100 | D10: =IF(C10=100,"✓ Done",IF(C10>0,"⏳ Active","☐ Pending")) | E10: "0"

[Repeat for Phases 1-11]

A23: "🎯 CURRENT WEEK FOCUS"
B23: =ROUNDUP((TODAY()-$B$4)/7,0) (Calculates current week number)

A25: "⚡ THIS WEEK'S TASKS"
A26: [Pull from Phase_Tracker where Week = Current Week]
     Formula: =FILTER(Phase_Tracker!C:C, Phase_Tracker!B:B=B23)

A30: "🔥 VELOCITY TRACKER"
[Create line chart with:]
X-axis: Week 1-12
Y-axis: Tasks Completed
Data:  =COUNTIFS(Phase_Tracker!B:B,ROW()-30, Phase_Tracker!D:D,"✓")

A40: "⚠️ ALERTS & BLOCKERS"
A41: =FILTER(Phase_Tracker!C: I, Phase_Tracker!I:I="YES")
     [Shows only blocked tasks]

F6: "📈 SKILL MASTERY SCORE"
G6: =AVERAGE(Skill_Matrix!C:C)/5*100 & "%"
     [Format: 0%, Font 18pt Bold]
     [Create Gauge Chart if possible]

F10: "⏱️ HOURS THIS WEEK"
G10: =SUMIFS(Phase_Tracker!E:E, Phase_Tracker!B:B, B23)

F12: "📚 TOTAL HOURS INVESTED"
G12: =SUM(Phase_Tracker!E:E)

F14: "🎓 PROJECTS COMPLETED"
G14: =COUNTIF(Project_Log!D:D,"<>"&"")

```

### **Dashboard Charts:**

**Chart 1: Phase Completion Donut (C35: E45)**
- Type: Doughnut
- Data: Phase names + completion %
- Colors:  Gradient blue
- Center text: Overall %

**Chart 2: Weekly Burndown (F35:H45)**
- Type: Line with markers
- X:  Week 1-12
- Y:  Remaining tasks
- Trendline: Linear

**Chart 3: Skill Radar (C50:E65)**
- Type: Radar
- Data: From Skill_Matrix (6 categories)
- Fill: Semi-transparent blue

---

## 📋 SHEET 2: PHASE_TRACKER

### **Column Structure:**

```
A1: "Phase" (Freeze row 1, Bold, Fill Gray)
B1: "Week"
C1: "Task"
D1: "Status"
E1: "Hours Spent"
F1: "Target Hours"
G1: "Difficulty (1-5)"
H1: "Confidence (1-5)"
I1: "Blocker?"
J1: "Notes"
K1: "% Complete" (Hidden helper column)

[Column Widths:]
A: 8, B: 8, C: 35, D: 10, E:  12, F: 12, G: 12, H: 12, I: 10, J: 40

[Data Validation:]
D2:D100:  List = ☐,⏳,✓,⚠️,🔄
G2:G100: Whole number between 1 and 5
H2:H100: Whole number between 1 and 5
I2:I100: List = YES,NO

[Conditional Formatting:]
Rule 1: D: D = "✓" → Entire row GREEN fill (light)
Rule 2: D:D = "⚠️" → Entire row RED fill (light)
Rule 3: E:E > F:F → RED text bold
Rule 4: I:I = "YES" → ORANGE fill
Rule 5: H:H < 3 AND D:D = "✓" → YELLOW fill in H column
```

### **Data Rows (Sample with formulas):**

```
A2: 0 | B2: 0 | C2: "Mindset Shift Complete" | D2: ☐ | E2: 0 | F2: 2 | G2: 1 | H2: - | I2: NO | J2: ""

A3: 1 | B3: 1 | C3: "Learn AC vs DC" | D3: ☐ | E3: 0 | F3: 3 | G3: 2 | H3: - | I3: NO | J3: ""

A4: 1 | B4: 1 | C4: "24V DC Control Circuits" | D4: ☐ | E4: 0 | F4: 2 | G4: 2 | H4: - | I4: NO | J4: ""

A5: 1 | B5: 1 | C5: "NO/NC Contacts" | D5: ☐ | E5: 0 | F5: 2 | G5: 2 | H5: - | I5: NO | J5: ""

A6: 1 | B6: 1 | C6: "Relays & Contactors" | D6: ☐ | E6: 0 | F6: 3 | G6: 2 | H6: - | I6: NO | J6: ""

A7: 1 | B7: 1 | C7: "E-Stop Basics" | D7: ☐ | E7: 0 | F7: 3 | G7: 2 | H7: - | I7: NO | J7: ""

A8: 1 | B8: 1 | C8: "Motor Starter (DOL)" | D8: ☐ | E8: 0 | F8: 4 | G8: 3 | H8: - | I8: NO | J8: ""

A9: 1 | B9: 1 | C9: "Read Control Wiring Diagram" | D9: ☐ | E9: 0 | F9: 2 | G9: 2 | H9: - | I9: NO | J9: ""

A10: 2 | B10: 2 | C10: "PLC Architecture" | D10: ☐ | E10: 0 | F10: 3 | G10: 2 | H10: - | I10: NO | J10: ""

A11: 2 | B11: 2 | C11: "Digital vs Analog I/O" | D11: ☐ | E11: 0 | F11: 3 | G11: 2 | H11: - | I11: NO | J11: ""

A12: 2 | B12: 2 | C12: "Sourcing vs Sinking (PNP/NPN)" | D12: ☐ | E12: 0 | F12: 4 | G12: 4 | H12: - | I12: NO | J12: ""

A13: 2 | B13: 2 | C13: "PLC Scan Cycle" | D13: ☐ | E13: 0 | F13: 5 | G13: 4 | H13: - | I13: NO | J13: ""

A14: 2 | B14: 2 | C14: "Watchdog & Determinism" | D14: ☐ | E14: 0 | F14: 3 | G14: 3 | H14: - | I14: NO | J14: ""

A15: 2 | B15: 2 | C15: "Draw I/O List" | D15: ☐ | E15: 0 | F15: 2 | G15: 2 | H15: - | I15: NO | J15: ""

A16: 3 | B16: 3 | C16: "Ladder:  Contacts (NO/NC)" | D16: ☐ | E16: 0 | F16: 3 | G16: 2 | H16: - | I16: NO | J16: ""

A17: 3 | B17: 3 | C17: "Ladder: Coils" | D17: ☐ | E17: 0 | F17: 2 | G17: 2 | H17: - | I17: NO | J17: ""

A18: 3 | B18: 3 | C18: "Ladder: Latching (Seal-in)" | D18: ☐ | E18: 0 | F18: 3 | G18: 3 | H18: - | I18: NO | J18: ""

A19: 3 | B19: 3 | C19: "Ladder: Interlocks" | D19: ☐ | E19: 0 | F19: 3 | G19: 3 | H19: - | I19: NO | J19: ""

A20: 3 | B20: 3 | C20: "Project:  Motor Start/Stop" | D20: ☐ | E20: 0 | F20: 5 | G20: 3 | H20: - | I20: NO | J20: ""

A21: 3 | B21: 3 | C21: "Project: Lamp Blink Timer" | D21: ☐ | E21: 0 | F21: 3 | G21: 2 | H21: - | I21: NO | J21: ""

A22: 3 | B22: 3 | C22: "Project: Conveyor Run/Stop" | D22: ☐ | E22: 0 | F22: 4 | G22: 3 | H22: - | I22: NO | J22: ""

A23: 4 | B23: 4 | C23: "Timers: TON" | D23: ☐ | E23: 0 | F23: 3 | G23: 2 | H23: - | I23: NO | J23: ""

A24: 4 | B24: 4 | C24: "Timers: TOF" | D24: ☐ | E24: 0 | F24: 2 | G24: 2 | H24: - | I24: NO | J24: ""

A25: 4 | B25: 4 | C25: "Timers: TP (Pulse)" | D25: ☐ | E25: 0 | F25: 2 | G25: 2 | H25: - | I25: NO | J25: ""

A26: 4 | B26: 4 | C26: "Counters: CTU/CTD" | D26: ☐ | E26: 0 | F26: 3 | G26: 2 | H26: - | I26: NO | J26: ""

A27: 4 | B27: 4 | C27: "Rising/Falling Edge Detection" | D27: ☐ | E27: 0 | F27: 3 | G27: 3 | H27: - | I27: NO | J27: ""

A28: 4 | B28: 4 | C28: "Debouncing Concepts" | D28: ☐ | E28: 0 | F28: 3 | G28: 3 | H28: - | I28: NO | J28: ""

A29: 4 | B29: 4 | C29: "Project: Delay Motor Start" | D29: ☐ | E29: 0 | F29: 3 | G29: 3 | H29: - | I29: NO | J29: ""

A30: 4 | B30: 4 | C30: "Project: Product Counter" | D30: ☐ | E30: 0 | F30: 4 | G30: 3 | H30: - | I30: NO | J30: ""

A31: 4 | B31: 4 | C31: "Project: One-shot Logic" | D31: ☐ | E31: 0 | F31: 3 | G31: 3 | H31: - | I31: NO | J31: ""

A32: 5 | B32: 5 | C32: "ST:  IF/CASE Statements" | D32: ☐ | E32: 0 | F32: 4 | G32: 2 | H32: - | I32: NO | J32: ""

A33: 5 | B33: 5 | C33: "ST: FOR/WHILE/REPEAT Loops" | D33: ☐ | E33: 0 | F33: 4 | G33: 2 | H33: - | I33: NO | J33: ""

A34: 5 | B34: 5 | C34: "ST: Functions vs Function Blocks" | D34: ☐ | E34: 0 | F34: 6 | G34: 4 | H34: - | I34: NO | J34: ""

A35: 5 | B35: 5 | C35: "ST: Variables, Arrays, Enums" | D35: ☐ | E35: 0 | F35: 5 | G35: 3 | H35: - | I35: NO | J35: ""

A36: 5 | B36: 6 | C36: "ST:  Scan-safe Logic" | D36: ☐ | E36: 0 | F36: 8 | G36: 5 | H36: - | I36: NO | J36: ""

A37: 5 | B37: 6 | C37: "ST:  Non-blocking Design" | D37: ☐ | E37: 0 | F37: 8 | G37: 5 | H37: - | I37: NO | J37: ""

A38: 5 | B38: 6 | C38: "ST: State Machines" | D38: ☐ | E38: 0 | F38: 10 | G38: 5 | H38: - | I38: NO | J38: ""

A39: 5 | B39: 6 | C39: "Project: Rewrite Ladder in ST" | D39: ☐ | E39: 0 | F39: 6 | G39: 4 | H39: - | I39: NO | J39: ""

A40: 5 | B40: 6 | C40: "Project: ST Conveyor Controller" | D40: ☐ | E40: 0 | F40: 8 | G40: 4 | H40: - | I40: NO | J40: ""

A41: 6 | B41: 7 | C41: "Pattern: State Machine" | D41: ☐ | E41: 0 | F41: 8 | G41: 4 | H41: - | I41: NO | J41: ""

A42: 6 | B42: 7 | C42: "Pattern: Interlock" | D42: ☐ | E42: 0 | F42: 4 | G42: 3 | H42: - | I42: NO | J42: ""

A43: 6 | B43: 7 | C43: "Pattern: Fault Handling" | D43: ☐ | E43: 0 | F43: 6 | G43: 4 | H43: - | I43: NO | J43: ""

A44: 6 | B44: 7 | C44: "Pattern: Startup/Shutdown Sequence" | D44: ☐ | E44: 0 | F44: 5 | G44: 4 | H44: - | I44: NO | J44: ""

A45: 6 | B45: 7 | C45: "Pattern: Manual/Auto Mode" | D45: ☐ | E45: 0 | F45: 5 | G45: 3 | H45: - | I45: NO | J45: ""

A46: 6 | B46: 7 | C46: "Project: Conveyor with Faults" | D46: ☐ | E46: 0 | F46: 6 | G46: 4 | H46: - | I46: NO | J46: ""

A47: 6 | B47: 7 | C47: "Project: Reset Logic" | D47: ☐ | E47: 0 | F47: 3 | G47: 3 | H47: - | I47: NO | J47: ""

A48: 6 | B48: 7 | C48: "Project: Mode Selection" | D48: ☐ | E48: 0 | F48: 4 | G48: 3 | H48: - | I48: NO | J48: ""

A49: 7 | B49: 8 | C49: "Proximity/Photo Sensors" | D49: ☐ | E49: 0 | F49: 4 | G49: 2 | H49: - | I49: NO | J49: ""

A50: 7 | B50: 8 | C50: "Encoders (Incremental/Absolute)" | D50: ☐ | E50: 0 | F50: 5 | G50: 4 | H50: - | I50: NO | J50: ""

A51: 7 | B51: 8 | C51: "VFD Basics" | D51: ☐ | E51: 0 | F51: 6 | G51: 4 | H51: - | I51: NO | J51: ""

A52: 7 | B52: 8 | C52: "Speed Control (Analog vs Fieldbus)" | D52: ☐ | E52: 0 | F52: 5 | G52: 4 | H52: - | I52: NO | J52: ""

A53: 7 | B53: 8 | C53: "Project: Position-based Stop" | D53: ☐ | E53: 0 | F53: 5 | G53: 4 | H53: - | I53: NO | J53: ""

A54: 7 | B54: 8 | C54: "Project: VFD Speed Control" | D54: ☐ | E54: 0 | F54: 6 | G54: 4 | H54: - | I54: NO | J54: ""

A55: 7 | B55: 8 | C55: "Project:  Encoder Alarm" | D55: ☐ | E55: 0 | F55: 4 | G55: 3 | H55: - | I55: NO | J55: ""

A56: 8 | B56: 9 | C56: "Modbus RTU Basics" | D56: ☐ | E56: 0 | F56: 5 | G56: 4 | H56: - | I56: NO | J56: ""

A57: 8 | B57: 9 | C57: "Modbus TCP Basics" | D57: ☐ | E57: 0 | F57: 5 | G57: 4 | H57: - | I57: NO | J57: ""

A58: 8 | B58: 9 | C58: "EtherCAT Basics" | D58: ☐ | E58: 0 | F58: 8 | G58: 5 | H58: - | I58: NO | J58: ""

A59: 8 | B59: 9 | C59: "Project: PLC-Drive Communication" | D59: ☐ | E59: 0 | F59: 6 | G59: 4 | H59: - | I59: NO | J59: ""

A60: 8 | B60: 9 | C60: "Project: PLC-HMI Data Exchange" | D60: ☐ | E60: 0 | F60: 5 | G60: 4 | H60: - | I60: NO | J60: ""

A61: 9 | B61: 10 | C61: "TwinCAT Architecture" | D61: ☐ | E61: 0 | F61: 6 | G61: 3 | H61: - | I61: NO | J61: ""

A62: 9 | B62: 10 | C62: "PLC Tasks & Cycle Times" | D62: ☐ | E62: 0 | F62: 6 | G62: 4 | H62: - | I62: NO | J62: ""

A63: 9 | B63: 10 | C63: "EtherCAT Configuration" | D63: ☐ | E63: 0 | F63: 8 | G63: 5 | H63: - | I63: NO | J63: ""

A64: 9 | B64: 10 | C64: "Online Monitoring & Debugging" | D64: ☐ | E64: 0 | F64: 5 | G64: 3 | H64: - | I64: NO | J64: ""

A65: 9 | B65: 10 | C65: "Forcing & Debug Tools" | D65: ☐ | E65: 0 | F65: 4 | G65: 3 | H65: - | I65: NO | J65: ""

A66: 9 | B66: 10 | C66: "Project: PLC on Laptop" | D66: ☐ | E66: 0 | F66: 5 | G66: 3 | H66: - | I66: NO | J66: ""

A67: 9 | B67: 10 | C67: "Project:  Simulate I/O" | D67: ☐ | E67: 0 | F67: 4 | G67: 3 | H67: - | I67: NO | J67: ""

A68: 9 | B68: 10 | C68: "Project: Debug Scan Behavior" | D68: ☐ | E68: 0 | F68: 5 | G68: 4 | H68: - | I68: NO | J68: ""

A69: 10 | B69: 11 | C69: "Safety Relays vs Safety PLC" | D69: ☐ | E69: 0 | F69: 6 | G69: 4 | H69: - | I69: NO | J69: ""

A70: 10 | B70: 11 | C70: "E-Stop Philosophy" | D70: ☐ | E70: 0 | F70: 4 | G70: 4 | H70: - | I70: NO | J70: ""

A71: 10 | B71: 11 | C71: "Fail-safe Design Principles" | D71: ☐ | E71: 0 | F71: 6 | G71: 5 | H71: - | I71: NO | J71: ""

A72: 10 | B72: 11 | C72: "Commissioning Checklist" | D72: ☐ | E72: 0 | F72: 5 | G72: 4 | H72: - | I72: NO | J72: ""

A73: 10 | B73: 11 | C73: "Project: Safe Restart Logic" | D73: ☐ | E73: 0 | F73: 5 | G73: 4 | H73: - | I73: NO | J73: ""

A74: 10 | B74: 11 | C74: "Project: Fault Recovery Sequence" | D74: ☐ | E74: 0 | F74: 6 | G74: 5 | H74: - | I74: NO | J74: ""

A75: 11 | B75: 12 | C75: "CAPSTONE: Full Conveyor System" | D75: ☐ | E75: 0 | F75: 40 | G75: 5 | H75: - | I75: NO | J75: ""
```

---

## 📊 SHEET 3: SKILL_MATRIX

### **Structure:**

```
A1: "Skill Category" (Bold, Gray Fill, Freeze Row 1)
B1: "Specific Skill"
C1: "Current (1-5)"
D1: "Target"
E1: "Gap"
F1: "Phase"
G1: "Last Assessed"
H1: "Evidence/Notes"

[Column Widths:]
A: 20, B: 30, C: 12, D: 10, E:  8, F: 8, G: 15, H: 40

[Data Validation:]
C2:C100:  Whole number 1-5
D2:D100: Whole number 1-5

[Formulas:]
E2: =D2-C2 (Gap calculation)
E3: =D3-C3
...  (repeat for all rows)

[Conditional Formatting:]
C: C → Color Scale:  1=Red, 3=Yellow, 5=Green
E:E → If >0 RED, If =0 GREEN

[Data Rows:]
A2: "Fundamentals" | B2: "AC/DC Understanding" | C2: [input] | D2: 4 | E2: [formula] | F2: 1 | G2: [date] | H2: ""
A3: "Fundamentals" | B3: "Control Circuits" | C3: [input] | D3: 4 | E3: [formula] | F3: 1 | G3: [date] | H3: ""
A4: "Fundamentals" | B4: "PLC Scan Cycle" | C4: [input] | D4: 5 | E4: [formula] | F4: 2 | G4: [date] | H4: ""
A5: "Fundamentals" | B5: "I/O Configuration" | C5: [input] | D5: 4 | E5: [formula] | F5: 2 | G5: [date] | H5: ""
A6: "Fundamentals" | B6: "Sourcing/Sinking" | C6: [input] | D6: 4 | E6: [formula] | F6: 2 | G6: [date] | H6: ""

A7: "Programming" | B7: "Ladder Logic Reading" | C7: [input] | D7: 4 | E7: [formula] | F7: 3 | G7: [date] | H7: ""
A8: "Programming" | B8: "Structured Text" | C8: [input] | D8: 5 | E8: [formula] | F8: 5 | G8: [date] | H8: ""
A9: "Programming" | B9: "State Machines" | C9: [input] | D9: 5 | E9: [formula] | F9: 6 | G9: [date] | H9: ""
A10: "Programming" | B10: "Non-blocking Code" | C10: [input] | D10: 5 | E10: [formula] | F10: 5 | G10: [date] | H10: ""
A11: "Programming" | B11: "Timers & Counters" | C11: [input] | D11: 4 | E11: [formula] | F11: 4 | G11: [date] | H11: ""

A12: "Hardware" | B12: "Sensor Integration" | C12: [input] | D12: 4 | E12: [formula] | F12: 7 | G12: [date] | H12: ""
A13: "Hardware" | B13: "VFD Control" | C13: [input] | D13: 4 | E13: [formula] | F13: 7 | G13: [date] | H13: ""
A14: "Hardware" | B14: "Encoder Usage" | C14: [input] | D14: 4 | E14: [formula] | F14: 7 | G14: [date] | H14: ""

A15: "Communication" | B15: "Modbus RTU/TCP" | C15: [input] | D15: 4 | E15: [formula] | F15: 8 | G15: [date] | H15: ""
A16: "Communication" | B16: "EtherCAT" | C16: [input] | D16: 5 | E16: [formula] | F16: 8-9 | G16: [date] | H16: ""

A17: "Beckhoff/TwinCAT" | B17: "TwinCAT Proficiency" | C17: [input] | D17: 5 | E17: [formula] | F17: 9 | G17: [date] | H17: ""
A18: "Beckhoff/TwinCAT" | B18: "Online Debugging" | C18: [input] | D18: 4 | E18: [formula] | F18: 9 | G18: [date] | H18: ""
A19: "Beckhoff/TwinCAT" | B19: "Task Configuration" | C19: [input] | D19: 4 | E19: [formula] | F19: 9 | G19: [date] | H19: ""

A20: "Safety" | B20: "Fail-safe Design" | C20: [input] | D20: 5 | E20: [formula] | F20: 10 | G20: [date] | H20: ""
A21: "Safety" | B21: "Fault Handling" | C21: [input] | D21: 5 | E21: [formula] | F21: 6,10 | G21: [date] | H21: ""
A22: "Safety" | B22: "E-Stop Implementation" | C22: [input] | D22: 5 | E22: [formula] | F22: 10 | G22: [date] | H22: ""

[Add summary at bottom:]
A25: "AVERAGE SKILL LEVEL:"
B25: =AVERAGE(C2:C22)
[Format as 0. 0, with color scale]

A26: "READINESS SCORE (%):"
B26: =COUNTIF(C2:C22,">=4")/COUNTA(C2:C22)*100
[Format as 0%, Bold, Large]
```

---

## 📁 SHEET 4: PROJECT_LOG

```
A1: "Project Name" (Bold, Gray, Freeze)
B1: "Phase"
C1: "Date Started"
D1: "Date Completed"
E1: "Hours"
F1: "Technologies"
G1: "GitHub Link"
H1: "Screenshots"
I1: "Key Learnings"
J1: "Challenges"

[Column Widths:]
A: 25, B: 8, C: 12, D:  12, E: 8, F:  25, G: 30, H: 30, I: 35, J: 35

[Data Validation:]
C2:D100: Date format
E2:E100: Number

[Conditional Formatting:]
D:D → If not blank, row gets light green fill

[Pre-populated rows:]
A2: "Motor Start/Stop" | B2: 3 | C2: | D2: | E2: | F2: "Ladder Logic" | G2: | H2: | I2: | J2: |
A3: "Blinking Lamp Timer" | B3: 4 | C3: | D3: | E3: | F3: "TON, Ladder" | G3: | H3: | I3: | J3: |
A4: "Product Counter" | B4: 4 | C4: | D4: | E4: | F4: "CTU, Sensors" | G4: | H4: | I4: | J4: |
A5: "Conveyor Run/Stop" | B5: 3 | C5: | D5: | E5: | F5: "Ladder, Interlocks" | G5: | H5: | I5: | J5: |
A6: "ST Conveyor Control" | B6: 5 | C6: | D6: | E6: | F6: "Structured Text" | G6: | H6: | I6: | J6: |
A7: "State Machine Example" | B7: 6 | C7: | D7: | E7: | F7: "ST, State Pattern" | G7: | H7: | I7: | J7: |
A8: "Conveyor with Faults" | B8: 6 | C8: | D8: | E8: | F8: "ST, Fault Handling" | G8: | H8: | I8: | J8: |
A9: "VFD Speed Control" | B9: 7 | C9: | D9: | E9: | F9: "Analog I/O, VFD" | G9: | H9: | I9: | J9: |
A10: "Position-based Stop" | B10: 7 | C10: | D10: | E10: | F10: "Encoders" | G10: | H10: | I10: | J10: |
A11: "Modbus Communication" | B11: 8 | C11: | D11: | E11: | F11: "Modbus TCP" | G11: | H11: | I11: | J11: |
A12: "PLC-HMI Exchange" | B12: 8 | C12: | D12: | E12: | F12: "Communication" | G12: | H12: | I12: | J12: |
A13: "TwinCAT Simulation" | B13: 9 | C13: | D13: | E13: | F13: "TwinCAT, EtherCAT" | G13: | H13: | I13: | J13: |
A14: "Safety Logic" | B14: 10 | C14: | D14: | E14: | F14: "Safety PLC" | G14: | H14: | I14: | J14: |
A15: "CAPSTONE PROJECT" | B15: 11 | C15: | D15: | E15: | F15: "Full Stack PLC" | G15: | H15: | I15: | J15: |

[Summary:]
A18: "TOTAL PROJECTS COMPLETED:"
B18: =COUNTIF(D2:D15,"<>"&"")

A19: "TOTAL PROJECT HOURS:"
B19: =SUM(E2:E15)
```

---

## 📚 SHEET 5: RESOURCES

```
A1: "Topic" (Bold, Gray, Freeze)
B1: "Resource Type"
C1: "Title/Name"
D1: "Link"
E1: "Quality (1-5)"
F1: "Notes"
G1: "Date Used"

[Column Widths:]
A: 20, B: 15, C: 30, D: 40, E: 12, F: 35, G: 12

[Data Validation:]
B2:B100: List = Video,Course,Book,Article,Documentation,Tutorial,Forum
E2:E100: Whole number 1-5

[Conditional Formatting:]
E:E → Color scale 1=Red, 5=Green

[Pre-populated examples:]
A2: "PLC Basics" | B2: "Video" | C2: "PLC Programming Tutorial" | D2: | E2: | F2: | G2: |
A3: "Ladder Logic" | B3: "Course" | C3: "Ladder Logic 101" | D3: | E3: | F3: | G3: |
A4: "Structured Text" | B4: "Book" | C4: "IEC 61131-3 Programming" | D4: | E4: | F4: | G4: |
A5: "TwinCAT" | B5: "Documentation" | C5: "Beckhoff InfoSys" | D5: "https://infosys.beckhoff.com" | E5: 5 | F5: "Official documentation" | G5: |
A6: "State Machines" | B6: "Article" | C6: "State Machine Design in PLCs" | D6: | E6: | F6: | G6: |
A7: "EtherCAT" | B7: "Tutorial" | C7: "EtherCAT Configuration Guide" | D7: | E7: | F7: | G7: |
A8: "Modbus" | B8: "Documentation" | C8: "Modbus Protocol Spec" | D8: | E8: | F8: | G8: |
A9: "Safety" | B9: "Course" | C9: "Safety PLC Fundamentals" | D9: | E9: | F9: | G9: |
```

---

## 🎯 SHEET 6: CAPSTONE

```
A1: "Feature/Component" (Bold, Gray, Freeze)
B1: "Status"
C1: "Priority"
D1: "Hours Est."
E1: "Hours Actual"
F1: "Testing Status"
G1: "Notes"

[Column Widths:]
A: 30, B: 10, C: 10, D: 12, E: 12, F: 15, G:  40

[Data Validation:]
B2:B100: List = ☐,⏳,✓,⚠️
C2:C100: List = HIGH,MEDIUM,LOW
F2:F100: List = ☐,⏳,✓,⚠️

[Conditional Formatting:]
B:B = "✓" → Green fill
C:C = "HIGH" → Red text
E:E > D:D → Yellow fill

[Data:]
A2: "Start/Stop Logic" | B2: ☐ | C2: HIGH | D2: 4 | E2: 0 | F2: ☐ | G2: |
A3: "Auto/Manual Mode" | B3: ☐ | C3: HIGH | D3: 6 | E3: 0 | F3: ☐ | G3: |
A4: "Position Control" | B4: ☐ | C4: HIGH | D4: 8 | E4: 0 | F4: ☐ | G4: |
A5: "Fault Handling" | B5: ☐ | C5: HIGH | D5: 8 | E5: 0 | F5: ☐ | G5: |
A6: "Timer Integration" | B6: ☐ | C6: MEDIUM | D6: 4 | E6: 0 | F6: ☐ | G6: |
A7: "Counter Logic" | B7: ☐ | C7: MEDIUM | D7: 3 | E7: 0 | F7: ☐ | G7: |
A8: "HMI Variables" | B8: ☐ | C8: MEDIUM | D8: 5 | E8: 0 | F8: ☐ | G8: |
A9: "Safety Logic" | B9: ☐ | C9: HIGH | D9: 6 | E9: 0 | F9: ☐ | G9: |
A10: "E-Stop Implementation" | B10: ☐ | C10: HIGH | D10: 4 | E10: 0 | F10: ☐ | G10: |
A11: "Sensor Integration" | B11: ☐ | C11: HIGH | D11: 5 | E11: 0 | F11: ☐ | G11: |
A12: "Documentation" | B12: ☐ | C12: HIGH | D12: 8 | E12: 0 | F12: ☐ | G12: |
A13: "Code Review/Refactor" | B13: ☐ | C13: MEDIUM | D13: 5 | E13: 0 | F13: ☐ | G13: |
A14: "Testing Suite" | B14: ☐ | C14: HIGH | D14: 6 | E14: 0 | F14: ☐ | G14: |

[Summary:]
A16: "TOTAL FEATURES:"
B16: =COUNTA(A2:A14)

A17: "COMPLETED:"
B17: =COUNTIF(B2:B14,"✓")

A18: "COMPLETION %:"
B18: =B17/B16*100
[Format:  0%]

A20: "TESTING CHECKLIST:"
A21: "☐ Unit tests for each function block"
A22: "☐ Integration testing"
A23: "☐ Fault injection testing"
A24: "☐ Safety scenario testing"
A25: "☐ Performance/scan time analysis"
A26: "☐ Code review completed"
A27: "☐ Documentation complete"
```

---

## 🔧 SHEET 7: CALCULATIONS (Hidden Sheet)

```
This sheet contains helper calculations for the dashboard: 

A1: "Week_Number"
A2: =ROUNDUP((TODAY()-Dashboard! $B$4)/7,0)

B1: "Phase_0_Progress"
B2: =COUNTIFS(Phase_Tracker!$A: $A,0,Phase_Tracker!$D:$D,"✓")/COUNTIF(Phase_Tracker!$A:$A,0)*100

[Repeat for Phases 1-11]

M1: "Overall_Progress"
M2: =COUNTIF(Phase_Tracker!$D:$D,"✓")/COUNTA(Phase_Tracker!$D:$D)*100

N1: "Avg_Skill_Level"
N2: =AVERAGE(Skill_Matrix!$C:$C)

O1: "Readiness_Score"
O2: =COUNTIF(Skill_Matrix!$C:$C,">=4")/COUNTA(Skill_Matrix!$C:$C)*100

[Weekly task completion tracking:]
P1: "Week"
Q1: "Tasks_Completed"
P2: 1 | Q2: =COUNTIFS(Phase_Tracker!$B:$B,1,Phase_Tracker!$D:$D,"✓")
P3: 2 | Q3: =COUNTIFS(Phase_Tracker!$B: $B,2,Phase_Tracker!$D:$D,"✓")
...
P13: 12 | Q13: =COUNTIFS(Phase_Tracker!$B:$B,12,Phase_Tracker!$D:$D,"✓")

[Burndown data:]
R1: "Week"
S1: "Tasks_Remaining"
R2: 1 | S2: =COUNTA(Phase_Tracker!$D:$D)-COUNTIF(Phase_Tracker!$D:$D,"✓")
[Manual update or use complex formula based on date]
```

---

## 🎨 FORMATTING SPECIFICATIONS

### **Color Palette:**
- **Primary Blue:** RGB(0, 112, 192) - Headers
- **Light Blue:** RGB(217, 225, 242) - Sub-headers
- **Green (Success):** RGB(146, 208, 80) - Completed
- **Yellow (Warning):** RGB(255, 255, 0) - In Progress/Attention
- **Red (Alert):** RGB(255, 0, 0) - Blocked/Overdue
- **Orange:** RGB(255, 192, 0) - Blockers
- **Gray:** RGB(217, 217, 217) - Headers/Frozen

### **Font Standards:**
- Headers: Calibri 14pt Bold
- Subheaders:  Calibri 12pt Bold
- Data: Calibri 11pt
- Dashboard Metrics: Calibri 18pt Bold

### **Border Styles:**
- All data tables:  Thin borders around cells
- Header rows: Medium border bottom

---

## 📊 CHARTS TO CREATE

### **Dashboard Charts:**

**1. Phase Completion Donut**
- Location: Dashboard, Range C35:E45
- Data Source:  Calculations sheet, Phase progress columns
- Type: Doughnut chart
- Inner Text: Overall %

**2. Weekly Burndown Line**
- Location: Dashboard, Range F35:H45
- Data:  Calculations! R: S (Week vs Remaining)
- Type: Line with markers
- Add linear trendline

**3. Skill Radar**
- Location: Dashboard, Range C50:E65
- Data: Skill_Matrix, average by category
- Type: Radar chart

**4. Hours This Week vs Target**
- Location: Dashboard, smaller chart
- Type:  Gauge or bar
- Actual vs 15-20 hr target

---

## ⚙️ NAMED RANGES (For easier formulas)

```
Phase_Tracker_Status = Phase_Tracker!$D:$D
Phase_Tracker_Week = Phase_Tracker!$B:$B
Phase_Tracker_Phase = Phase_Tracker!$A:$A
Phase_Tracker_Hours = Phase_Tracker!$E:$E
Skill_Current = Skill_Matrix!$C:$C
Skill_Target = Skill_Matrix!$D:$D
Start_Date = Dashboard!$B$4
End_Date = Dashboard! $E$4
```

---

## 🚀 IMPLEMENTATION STEPS

1. Create new Excel workbook
2. Create all 7 sheets
3. Set up Dashboard layout with merged cells and titles
4. Build Phase_Tracker with data validation
5. Add all formulas to Calculations sheet
6. Link Dashboard to Calculations
7. Create Skill_Matrix with color scales
8. Set up Project_Log and Resources
9. Build Capstone tracker
10. Add all conditional formatting rules
11. Create named ranges
12. Insert charts
13. Hide Calculations sheet
14. Protect formulas (optional)
15. Save as .xlsx

---
