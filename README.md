# Project Apple · Site Capture

Offline-first web app for logging progress room by room on UCB Project Apple: each activity in a room has a 0 to 100% slider, and 100% closes it.
Address: https://sitecapture.projectcentral.org/
Data lives in Project Central's SharePoint (site *Project Apple Site Capture*: lists **Rooms**, **WorksToGo**, library **Photos**).
Sign-in is Project Central Microsoft 365 (Entra app *Apple Site Capture*). No data is stored in this repository.

Prepared by Project Central Assurance.


**v1.4.0 (15 Dec 2026)** – Scan room. Rooms has a Scan room button and each room page a Scan next room button. The camera is asked for only when one is tapped. Point it at the room tag (printed from Site Progress, Register, Room tags: a square label with a QR code holding R: and the room number) and the room opens; the camera stops at once. A room number shared by two rooms (A.GR.014 corridor and lift) asks which; a number not on this tablet's list says so and offers Scan again; any other QR code is ignored. The reader (jsQR, Apache 2.0, vendor/jsQR.js) is kept with the app, so scanning works with no signal. Finding rooms by building, floor and search is unchanged.

**v1.3.1 (10 Dec 2026)** – the Outbox list "Not sent – row no longer on the list" has two buttons. Download this list saves every set-aside entry to Excel (time, change, room, photos kept, why). Clear this list removes them from this phone after a confirm; the confirm warns if the list has not been downloaded first and says how many kept photos go with them. Entries set aside after the page was drawn are kept. The clear is recorded and shown (when, by whom, how many) once the list is empty.

**v1.3.0 (9 Dec 2026)** – rooms added in Site Progress (set-up workbook or Amendments) can be put on the tablets. Site Progress gives their rows WTG numbers from WTG-40001 and hands over a file of them (Register, Rooms not on the tablets); on the Outbox page, under Office · Add rows from Site Progress, an office user signed in as themselves chooses that file and the app adds the rooms and rows to the Rooms and WorksToGo lists. Rows and rooms already on the list are left as they are, so the same file can be chosen again safely. Items raised in the app are still numbered from WTG-30001 and never take a number from WTG-40001 up. Not offered on the shared tablet sign-in.

**v1.2.5 (26 Nov 2026)** – every entry now carries a person's name, never a sign-in address alone. The shared tablet still asks who is using it each day; a typed name is tidied ("MATTHEW_STRANGE" becomes "Matthew Strange") and must be a first name and surname. A personal sign-in uses the account's own name, and if the account has none the app asks once on that device. The name can be changed on the Outbox page for any sign-in.

**v1.2.4 (26 Nov 2026)** – when the status of a row with no figure changes (for example it is no longer Not applicable), the app now sends 0% with it. The tracker only takes a status from the app when a figure comes with it, so before this such entries stayed Not applicable on the tracker.

**v1.2.3 (25 Nov 2026)** – on a shared sign-in (listed under `sharedSignIns` in config.js) the app asks 'Who is using this tablet today?' when it opens, once a day, and puts the name on every entry: Last changed by reads 'Name (sign-in address)'. Names used before on the tablet are offered as one-tap buttons; the name can be changed from the Outbox page; an entry already saved keeps the name of the person who saved it. Personal sign-ins are not asked.

**v1.2.2 (24 Nov 2026)** – rows taken off the list in the office are now taken off every phone and tablet (one whole-list read, once, after this update; afterwards through the ordinary small update); a change waiting for a row that is no longer on the list is set aside and kept on record in the Outbox under 'Not sent', instead of waiting for ever; the chip counts while sending ('Sending… 3 of 42'); a change that cannot be sent shows the reason in the Outbox (for example a sign-in that is not allowed to change the list).

**v1.2.1 (24 Nov 2026)** – changes waiting on a phone are sent first, before the list is refreshed, so a slow or stalled refresh cannot hold them up; a request that gets no answer gives up after 90 seconds and is retried; the chip shows 'Updating list…' with a count; the room list is read on every sync so new rooms reach every phone; an app update no longer forces the whole list to be read again.

**v1.2.0 (24 Nov 2026)** – activity list brought into line with the tracker: BMS is now BMS 1st Fix and BMS 2nd Fix per room (Containment, Cabling, Panel Terminations, Field Terminations and IO Test no longer per room), and Walls 1st Fix and Walls 2nd Fix are added. The app and the tracker work side by side: an app figure is used by the tracker only if it was logged in the week.
