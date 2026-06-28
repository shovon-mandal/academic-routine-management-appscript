# Expected Google Sheet Structure

## Core Sheets

| Sheet Name | Purpose |
|---|---|
| `CSE` | Main routine builder sheet |
| `Data` | Source routine data for day/evening extraction |
| `Faculty` | Faculty-wise routine output |
| `Section` | Section-wise routine output |
| `Course Offerings` | Course, credit, section, teacher and shift mapping |

## Key Ranges

| Range | Purpose |
|---|---|
| `CSE!C7:AI125` | Main dropdown routine grid |
| `Data!A5:AH125` | Day routine source data |
| `Data!A158:AI275` | Evening routine source data |
| `Faculty!C5` | Faculty selection/input cell |
| `Section!C5` | Section selection/input cell |
| `Faculty!A8:G` | Faculty output area |
| `Section!A8:G` | Section output area |

## Course Offerings Expected Columns

The routine builder script reads the following zero-based indexes:

| Column | Meaning |
|---|---|
| B | Course Code |
| D | Credit |
| E | Section |
| F | Teacher |
| H | Evening marker (`EVE`) |

You can modify these indexes inside `buildOfferingMaps_()` if your Course Offerings sheet uses another format.
