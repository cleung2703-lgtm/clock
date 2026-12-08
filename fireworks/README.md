# Sydney Fireworks · Clock on + off

Time clock for the fireworks crews. It lives in the `fireworks` folder of the warehouse clock's repo,
so the address is **cleung2703-lgtm.github.io/clock/fireworks/**. It uses the same Firebase project
and the same logins as the warehouse clock, but keeps its data in separate `fw_` collections.

- `index.html`: the app (clock screen, manager page, upload, camera, sign-in)
- `allocation-reader.js`: reads the Staff Allocation Excel
- `fireworks-excel.js`: builds the weekly timesheet Excel
- `config.js`: Firebase settings and manager logins

## Setup (once)

1. Upload this `fireworks` folder to the GitHub repo `cleung2703-lgtm/clock` (Add file → Upload files, drag the folder in, Commit).
2. Firebase console → Firestore → Rules: add the block from `firestore-rules.txt` inside `match /databases/{database}/documents { … }`, next to the warehouse rules, then Publish.
3. Open the address on the clock device, sign in, tap Manager and create the PIN.
4. Manager → Upload staff allocation → pick the Excel → tick the weeks → Load.
5. Under Workers, set each person's rate per job.

## Every week

Manager → **Upload staff allocation** → pick the whole Staff Allocation Excel (all tabs is fine) → only this week and later are ticked → Load.
Re-upload whenever the allocation changes; it replaces that week's roster and never touches clock-ons.

## How it reads the Excel

Any tab with a header row of **Day, SOS (On Site), Venue, Staff** is a week. The Day cell can be merged down
over its jobs. Reading stops at the DRY ICE ORDER / WAGES blocks. Other tabs are ignored. "Machine Only",
blanks and TBC in Staff are treated as no person; "TBC" in SOS is kept as TBC (no late check).

## Rules the system follows

- A photo is needed to clock on. Then the job notes (the Job column of the staff allocation) show until they tap Done.  To clock off they answer two Yes/No questions: "Is any gear missing?" (Yes → tell Fred) and "Is any gear broken?" (Yes → repair desk with a note), with an optional box to say what. Anything missing or broken shows in red at the top of the manager screen, on the shift, and in the Excel. No photo. Workers never see their times. People who've finished move to the bottom, greyed out.
- Clock screen shows everyone on today's allocation, with venue and SOS time; the day rolls over at 4am so night jobs finish on the right day.
- Same person, same day, same venue = one job and one clock-on (e.g. Curzon S.V + Curzon G.B), using the earliest SOS. Someone at two different venues picks which one they're starting.
- Late = clocked on after the SOS time. Not clocked on = SOS time has passed with no clock-on.
- "Not on the list?" lets someone who swapped in clock on; the roster check marks them "Not on allocation".
- Pay = finished shifts × the worker's rate per job.
- Photos are kept 8 weeks. NSW workplace surveillance law: staff need 14 days' written notice of the camera.
