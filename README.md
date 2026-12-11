# CTLI Admin

**Open the site: https://connect-ctli.github.io/CTLI-Admin/**

Forms and templates for staff at the Cape Teaching and Leadership Institute (CTLI). Staff complete the forms in a browser, save their work as a draft file, and create a PDF to sign and submit.

> **Disclaimer:** These online forms were created to help staff at the CTLI complete official documents. They do not replace the official forms, instruments or any WCED directive. Where a form here and the official version differ, the official version applies. Check your completed documents before you sign them.

## Forms on the site

| Form | Address | Type |
|---|---|---|
| EMS PMDS: OBE Performance Instrument (2027/28) | [/pmds/](https://connect-ctli.github.io/CTLI-Admin/pmds/) | Online form, save draft, create PDF |
| PMDS How-to guide | [/pmds/howto.html](https://connect-ctli.github.io/CTLI-Admin/pmds/howto.html) | Guide |
| Subsistence and Transport Claim (private motor transport) | [/travel-claim/](https://connect-ctli.github.io/CTLI-Admin/travel-claim/) | Online form, sends to claims tracker, create PDF |
| Application for Leave of Absence (Z1 (a)) | [/leave/](https://connect-ctli.github.io/CTLI-Admin/leave/) | Online form, sends to leave tracker, print for HR |
| Request / requisitioning form (Addendum 10) with WCG002 BAS allocation | [/requisition/](https://connect-ctli.github.io/CTLI-Admin/requisition/) | Online form, save draft, create PDF |
| ITOPSCOM application for ICT items and services (v1.2) | [/itopscom/](https://connect-ctli.github.io/CTLI-Admin/itopscom/) | Online form, save draft, create PDF |
| VA 26A official transport request (travel requisition) | [/transport-request/](https://connect-ctli.github.io/CTLI-Admin/transport-request/) | Online form, save draft, create PDF |
| Catering and venue booking (internal confirmation of booking logistics) | [/catering-booking/](https://connect-ctli.github.io/CTLI-Admin/catering-booking/) | Online form, save draft, create PDF |
| Hostel accommodation register (guests, rooms allocated, printed for key signatures) | [/hostel-register/](https://connect-ctli.github.io/CTLI-Admin/hostel-register/) | Online form, sends to bookings tracker, create PDF |
| Weekly catering schedule (Feedem) | [/catering-schedule/](https://connect-ctli.github.io/CTLI-Admin/catering-schedule/) | Builds from booking files, create PDF |
| Register builder: attendance, event, accommodation and weekly staff registers | [/register/](https://connect-ctli.github.io/CTLI-Admin/register/) | Online form, create PDF |
| Participant profile workbook (one PLO: participants, attendance, dashboard, registers, claims, finances, LMS export) | [/participant-profile/](https://connect-ctli.github.io/CTLI-Admin/participant-profile/CTLI_Participant_Profile_Template.xlsx) | Excel template, download |
| Business Case for Procurement Needs (Addendum 17) | [/business-case/](https://connect-ctli.github.io/CTLI-Admin/business-case/) | Online form, save draft, create PDF (Word template and fillable PDF also kept) |

## The access page

The main page is **CTLI Admin Access**, a formal directory of the forms and tools:

- **Staff services:** Personal administration (leave, S&T claim, VA 26A transport request, PMDS) and People and induction (Intern Development Pathway).
- **Programme cycle:** 1 Plan, 2 Design and develop, 3 Deliver, 4 Evaluate and improve.
- **Administration:** Procurement documents (business case, requisition, ITOPSCOM application), Calendar and key dates (the 2027 key dates calendar and its source minutes and circulars) and Records and trackers (leave tracker, travel claim tracker, weekly catering schedule, bookings tracker), marked as restricted.

Each entry shows the official title, a short description, the type (online form, web page, Excel workbook, Google Sheet), the output and the owner where there is one, with an Open or Download button. Related documents (How-to guides, templates, PDFs) are listed under the entry. The index on the left shows only the three headings (Staff services, Programme cycle, Administration); click a heading to open its sections, one heading at a time. The right side stays empty until a section is chosen, and closes again when its heading is closed. A section can be linked directly (for example `#s-deliver`), which opens it and its heading. Search looks across every section and shows all matches. **Guidance** (top right) holds the notes on browsers, drafts, PDFs and restricted items; the disclaimer and enquiries contact are in the footer.

**Adding a tool:** open `index.html`, find the `ITEMS` list near the bottom and copy a line. Set the section with `f:` (`admin`, `people`, `plan`, `design`, `deliver`, `evaluate`, `manage`), then the title, one-line description, link and tags (`Online form`, `PDF`, `Tracker`, `Web page`, `Excel template`, `Google Sheet`, `Dashboard`). `owner:` shows who looks after it, and related links go in `more`. A line with an empty link shows as "Link to follow". Sections are in the `FOLDERS` list just above.

## Repository layout

```
CTLI-Admin/
├── index.html                  Access page listing all forms
├── README.md                   This page
├── favicon.svg                 Site icon (also built into each page)
├── pmds/
│   ├── index.html              PMDS performance instrument
│   └── howto.html              PMDS How-to guide
├── travel-claim/
│   ├── index.html              S&T claim: certificate, Z43 and Z43-2
│   └── Code.gs                 Apps Script for the travel claim tracker (copy, not run from here)
├── leave/
│   ├── index.html              Z1 (a) leave application
│   └── Code.gs                 Apps Script for the leave tracker (copy, not run from here)
├── requisition/                Addendum 10 and WCG002
├── calendar/                   Key Dates 2027 (index.html) and the source documents (docs/)
├── transport-request/          VA 26A official transport request
├── itopscom/                   ITOPSCOM application (online form and the Word template)
├── catering-booking/           Booking logistics confirmation, Code.gs for the bookings tracker
├── hostel-register/            Hostel accommodation register (guests and rooms)
├── catering-schedule/          Weekly catering schedule
├── register/                   Register builder
├── participant-profile/        Participant profile workbook (Excel)
└── business-case/
    ├── index.html              Business case online form
    ├── Business_Case_Procurement_Needs_Fillable.pdf
    └── Business_Case_Procurement_Needs_Template.docx
```

Each online form is a single self-contained HTML file. The Western Cape Government logo and any images are built into the files, so no other files or setup are needed.

## For staff using the forms

- Use **Google Chrome** or **Microsoft Edge** on a computer.
- **Your work stays on your computer.** The forms run in your browser and nothing is sent anywhere until you send the PDF yourself. The exceptions are the leave form and the travel claim: **Submit to leave tracker** and **Submit to tracker** send that application or claim to the unit's tracker. Work is saved automatically in that browser on that computer.
- Use **Save draft** to download a small `.json` file with your work, and **Open draft** to load it again, on any computer.
- **Create PDF** lists anything still missing, suggests a file name and opens the print window. Choose **Save as PDF**, paper size **A4** and margins **Default**. If colours are missing, tick **Background graphics** under *More settings*.
- On a shared computer, clear the form when you are done.

### PMDS performance instrument

- Complete the **Info sheet** first: names, titles and dates then fill in on every annexure.
- KRA and CMC weights must each total 100%. Scores, the 70% KRA and 30% CMC results and the final score calculate as ratings are chosen.
- The Work Plan prints in landscape; when a KRA runs onto a new page it is repeated with "(continued)".
- Full instructions: [How-to guide](https://connect-ctli.github.io/CTLI-Admin/pmds/howto.html).

### Subsistence and Transport Claim

- Fill in **My details** and **My vehicle** once and save a draft. Next month, open the draft and click **New month**: journeys and amounts clear, and your details, vehicle, tariff and routes stay.
- **Add journey** with **Add return trip** adds both legs. Routes are remembered, so choosing the same places fills in the kilometres.
- Odometer readings follow on from the previous trip. If the car was used privately in between, type the actual reading.
- Kilometres total on the Z43-2 and carry to the Z43. With a tariff per km entered, amounts carry to the travel allowance line on the certificate.
- On page 1 you can type the surname, initials and rank of the checking officer (Certified correct) and of the person approving the claim, if you know them. They are remembered with your details for the next claim. Their signatures and dates stay blank.
- Detailed claim information (page 1): **Fill from journeys** makes one line per reason (with its return trips), showing the dates, times, days and kilometres. Its amount comes from the journeys on the Z43-2 (kilometres times the tariff per km), and the lines add up exactly to the kilometre allowance on the certificate. These lines stay linked to the journeys: change a distance on the Z43-2 and the line updates. Anything you type into a filled line stays as typed (clear it to link it again).
- For lines you fill in yourself, the amount works itself out as days (or hours) times the rate, unless you type an amount (clear it to bring the formula back). The lines are added up in "Total of the lines above". If that total does not match the total of the amounts on the certificate, a note shows on screen and in the Create PDF check.
- Distances and odometer readings are kept to one decimal place (typed values are rounded when you leave the box), so totals never show long decimals.
- Changing the kilometres of a journey on the Z43-2 also changes the later journeys on the same date along the same road (for example the return trip), unless their distance was typed in separately. The saved route is updated to the new distance too.

- **Submit to tracker** sends the month's claim to the CTLI travel claim tracker as *Submitted*. Choose your unit under My details first. Changed something after submitting? Submit again: the new version replaces the old one until the claim has been checked.

#### For the claims administrator: connecting the travel claim tracker

1. Open the Travel Claim Tracker in Google Sheets. Go to **Extensions > Apps Script**, delete the sample code, paste in everything from `travel-claim/Code.gs` and save.
2. Reload the sheet. Click **CTLI Travel > Set up tracker** and allow access. This builds the tabs: Start Here, Claims, Journeys, Amounts by Month, Km by Month, Staff, Settings and Form Log.
3. **Deploy > New deployment > Web app**, Execute as **Me**, Who has access **Anyone**. Copy the web app URL.
4. In `travel-claim/index.html` on GitHub, replace the TRACKER_URL value with the URL and commit (already done for the current tracker).
5. Work the claims on the Claims tab: update **Status** (Submitted, Checked, Sent to finance, Paid, Returned), **Sent to finance**, **Paid on** and **Checked by**. Once a claim is past Submitted, staff cannot replace it from the form. Set it to Returned if they must resubmit.

### Application for Leave of Absence

- Fill in **My details** once: choose your unit and your name as it appears on the leave tracker, and type your Persal number.
- Fill in the dates on the form. Working days and part-day hours are worked out for you.
- **Submit to leave tracker** adds the application to the tracker as *Pending* and gives a reference such as MF_3_27. **Print for HR** prints the form with that reference at the top. Sign it and hand it in.
- Changing the dates after submitting means submitting again. **New application** clears the leave and keeps your details.

#### For the leave administrator: connecting the tracker

1. Open the leave tracker in Google Sheets. Go to **Extensions > Apps Script**, delete the sample code, paste in everything from `leave/Code.gs` and save.
2. Reload the tracker. A **CTLI Leave** menu appears. Click **CTLI Leave > Set up form connection** and allow access when Google asks. This adds Unit and Persal number columns to the Staff tab, a Unit list on Settings, and two new tabs: **Other Leave** and **Form Log**.
3. Type each person's Persal number in the new Staff column. Until a Persal number is there, the tracker accepts that person's applications with a warning.
4. In Apps Script, click **Deploy > New deployment**, type **Web app**, Execute as **Me**, Who has access **Anyone**. Deploy and copy the web app URL.
5. In `leave/index.html` on GitHub, find `PASTE_WEB_APP_URL_HERE` near the bottom and replace it with the URL. Commit. The form shows "Connected to ..." when it works.
6. After changing the script later, use **Deploy > Manage deployments > Edit > New version** so the URL stays the same.

Where the leave goes: annual, sick, family responsibility and special leave go to their own tabs. Adoption, pre-natal, maternity and union leave go to Special Leave with that type. Temporary incapacity, occupational injury and unpaid leave go to Other Leave. Every submission is also listed on Form Log. HR still approves on paper; the administrator changes *Pending* to *Approved* and the *Leave form received* column to *Yes* as usual.

Adding another unit: add the unit to the Unit list on Settings and set Unit for its staff on the Staff tab; the form then lists those names under that unit. A unit that wants its own tracker copies the tracker, and its spreadsheet ID goes into `UNIT_TRACKERS` at the top of the script.

### Register builder

- Choose the kind of register: one-day attendance, multi-day attendance (a signature column per day, four days to a set of pages), event register with Persal and designation, accommodation register with room and key, or the weekly staff register for a month.
- Paste names from Excel, one person per line, or leave it empty for a blank register. Blank rows fill the last page. The staff register shades public holidays.
- The letterhead contact (top right) is kept in the browser and shared with the booking and schedule pages.

### Catering and venue booking, and the weekly catering schedule

- Staff complete the booking form and click **Submit booking**. The booking goes to the **CTLI Catering and Venue Bookings** Google Sheet as *Submitted*, with a reference such as BK-270104-001, and a PDF of the confirmation is saved in the Drive folder "CTLI Booking Confirmations" and linked on its row. Nothing needs to be emailed.
- Changed a booking? Submit again: the row and PDF are updated, until logistics marks it *Confirmed* or *Cancelled*.
- A booking that needs hostel accommodation gets a second, shaded row directly below it on the sheet (Type: Accommodation, ref ending -H) with the hostel dates, females, males and meals, linked to the same PDF. Support Services confirms or cancels it on its own row. If the hostel is no longer needed and the booking is resubmitted, the accommodation row is removed (unless it was already confirmed).
- Every Friday the logistics manager opens the weekly catering schedule, chooses next week and clicks **Load bookings from the tracker**. All bookings for the week come in at once; the venue allocated on the tracker replaces the preferred venue, and the week's hostel accommodation is listed in its own table at the end with total guests. Loading again refreshes rows instead of doubling them. Rows marked Catering print in bold.
- Bookings made outside the system can still be added: **Or add booking files** reads booking PDFs (from the form or saved from the Word template) and draft files.

### Hostel accommodation register

- The programme coordinator types the hostel booking reference (ending in **-H**, from the booking) and clicks **Look up**: the intervention, dates and the number of females and males fill in.
- They copy the guests from the **Hostel Register Copy** sheet of the Participant Profile workbook (a Females block and a Males block, each with Surname, Name, Gender, Persal Number, Cellphone Number, School/Office/District and District) and paste them into the form, then click **Submit to Support Services**. Females and males are on separate registers, because they stay in different blocks: **Block C for females, Block B for males**. The guests go to the **Guests** tab of the bookings sheet, and rooms are allocated from the **Rooms** tab by gender, with a free bed on every night of the stay; a group fills its own rooms first. A PDF of the register is saved in the Drive folder and linked on the booking's Accommodation row (**Register PDF**).
- The rooms come back to the form. **Create PDF** prints the two registers (Females, Block C and Males, Block B), each on its own page, for guests to sign for their keys. The PDF saved for Support Services has the same two registers.
- Resubmitting keeps the rooms already given. Once Support Services fills **Key out** for the booking, the register can only be changed on the sheet.
- On the sheet, Support Services can change any room, fill **Key out** and **Key returned**, and see who is in each room on any night on **Occupancy**. **CTLI Bookings > Allocate rooms for a booking** gives rooms to guests added by hand.
- The **Rooms** tab starts with 30 dummy rooms, two beds each: B01 to B15 in Block B for men and C01 to C15 in Block C for women. Replace them with the real rooms: room, block, gender (F, M or blank for any), beds, and Status (set Out of service to stop a room being used).

#### For the logistics manager: connecting the bookings tracker

1. Create a new Google Sheet, for example "CTLI Catering and Venue Bookings". Go to **Extensions > Apps Script**, delete the sample code, paste in everything from `catering-booking/Code.gs` and save.
2. Reload the sheet. Click **CTLI Bookings > Set up tracker** and allow access (the sheet, and Drive for the PDFs). This builds Start Here, Bookings and Form Log, and creates the Drive folder. After pasting a newer version of the code into an existing tracker, run **Set up tracker** again: it adds what is missing (the Type, Guests and Register PDF columns, and the Rooms, Guests and Occupancy tabs) and leaves everything else as it is.
3. **Deploy > New deployment > Web app**, Execute as **Me**, Who has access **Anyone**. Copy the web app URL.
4. Put the URL in `TRACKER_URL` in both `catering-booking/index.html` and `catering-schedule/index.html` on GitHub, and commit (already done for the current tracker).
5. Share the Drive folder "CTLI Booking Confirmations" with anyone else who must open the PDFs.

### Participant profile workbook

- An Excel workbook for one PLO. Fill in the PLO details on **Start Here**, type each participant once on **Participants** and mark P or A each day. The dashboard, daily register, accommodation register, travel claims, finances and the dashboard/LMS export fill themselves.
- Colours match the CTLI Admin forms: navy tabs and headings are where you type, light blue tabs are reports and registers.
- It works in Excel. In Google Sheets, use File > Import to open it.
- It holds personal information (ID numbers and contact details). Keep completed copies on WCED systems only.

### VA 26A official transport request

- Prints exactly like the VA 26A template (A4, Arial): every label and line sits where it is on the Word form, with "Transport form" at the foot of the page.
- Type straight on the form. Your own details (contact person, extension, Voyager number, cell number, rank, full name and ID number) and the allocation codes are remembered in your browser for the next request. **New request** clears only the journey.
- The allocation codes start as the CTLI codes from the template (DCT, WED 1.3: Education Management, No project, Voted funds, Non-asset related, City of Cape Town). Change them if a journey is funded differently.
- Click SINGLE or RETURN, and YES or NO, to circle the choice. Dates print as dd/mm/yyyy (dd/mm/yy in the narrow air travel lines).
- Longer entries (addresses, destinations, hotel, from and to, the agent, purpose and places) carry on onto the line below when they do not fit, and the rest of the form moves down. Short entries such as dates, times and flight numbers print smaller instead. If the form would run past one page, it tells you to shorten something.
- Air travel must be approved by the Director.
- **Fillable PDF** (button in the toolbar) downloads the form as a PDF whose fields can still be filled in or changed in Adobe Acrobat Reader or any PDF viewer that supports forms: everything you typed is already filled in, the empty spaces are ready for whoever completes the next section, and the tick boxes can be ticked. The page is drawn as it looks in your browser (with your computer's fonts), so the background is a high-resolution image and the typed entries are in Helvetica. It needs an internet connection the first time, to load two helper files. **Create PDF** still makes the normal flat PDF for printing.

### Key Dates 2027 (calendar)

- The page shows the twelve months as small calendars with coloured dots. Select a date to see what is on that day, or a month name to see the whole month; until then the side panel shows what is coming up.
- Covers the dates CTLI forms depend on: ITOPSCOM meetings (09:00-12:00) and closing dates for applications, the 2027 school terms, public holidays, and the WCED bid committee dates (switched off by default, as CTLI is not using that route yet). A "Coming up" list shows the next dates from today.
- **Add to my calendar** downloads the dates being shown as a calendar file for Outlook or Google Calendar. Filter choices are remembered in the browser.
- Sources: ITOPSCOM Minute 0007/2026, Procurement Management Minute 0001/2026 (bid committee), the DBE 2027 calendar for public schools (term dates), and the Public Holidays Act. The minutes and circulars are kept in calendar/docs/.
- **QMS is not shown:** the 2027 QMS calendar applies to institution-based educators (teachers, therapists and counsellors at schools) only. Office-based educators, including CTLI staff, are on the EMS PMDS (April to March cycle); its 2027/28 calendar can be added when the minute is issued.
- **PLOs 2027 (draft):** the professional learning opportunities for Terms 1 to 4 by phase (Foundation, Intermediate and Senior Phase, Inclusive Education), with duration, mode and APP reference. Choose a phase in the filter bar to see one phase only. FET band and Professional Development PLOs are listed under "PLOs still to be scheduled" until their dates are set. Two dates in the draft list said 2026 and are shown in 2027, marked for checking. The list is kept in t6/plo_data.py in the build files; send the updated schedule and the calendar will be regenerated.
- To add more dates, open calendar/index.html, find the EVENTS list near the top of the script, and add a line for each date, for example {d:'2027-06-15',cat:'plo',t:'Course name',ph:'Foundation Phase',info:'5 days · Face-to-face'}.
- The ITOPSCOM application form lists the 2027 meetings and picks the next one whose closing date has not passed.

### ITOPSCOM application: ICT items and services

- Prints exactly like the WCED ITOPSCOM template (v1.2): four A4 pages in Century Gothic, with the same sections on each page as the Word form. Page 1: header, summary of request, A Directed to, B Equipment/Services Required, C Motivation. Page 2: D Applicant detail, E Recommendation by the director, F Declaration by the programme manager. Page 3: G Confirmation, H CeI Corporate Services Manager, I IT Operational Committee, J IT Steering Committee. Page 4: Notes.
- Type straight on the form: the summary in the grey box, up to three items with costs (the total works itself out, and the amount next to the R in section F fills in from it; type over it if the amount is different), the motivation on the ruled lines, and your details. Click the boxes to tick the funding source, the ICT confirmation and the committee's escalation.
- Entries that would not fit the space on the template print slightly smaller; if something is still too long, the form tells you to shorten it or attach an annexure (note 2).
- Type the ITOPSCOM meeting date in the panel and the form gives the last day to get the signed application to the Secretariat (7 days before).
- The layout relies on Century Gothic, which comes with Windows and Microsoft Office. On a computer without it, the text prints in a similar font.
- **Fillable PDF** (button in the toolbar) downloads the form as a PDF whose fields can still be filled in or changed in Adobe Acrobat Reader or any PDF viewer that supports forms: everything you typed is already filled in, the empty spaces are ready for whoever completes the next section, and the tick boxes can be ticked. The page is drawn as it looks in your browser (with your computer's fonts), so the background is a high-resolution image and the typed entries are in Helvetica. It needs an internet connection the first time, to load two helper files. **Create PDF** still makes the normal flat PDF for printing.

### Request / requisitioning form (Addendum 10)

- Prints the Addendum 10 in landscape and the WCG002 BAS allocation attachment in portrait. Your institution details, names and allocation codes stay for the next requisition.
- The requisition date fills the date boxes and the signature dates; the allocation amount fills the rand and cent boxes on the WCG002. Attach the supplier's quotation.

### Business Case for Procurement Needs

- Type straight into the form. Text boxes grow as you type and run onto the next page if needed, so there is no need to resize rows or set a print area.
- Fill in the service name at the top: it becomes the PDF file name, as the guide on the form asks.
- Reminders show while you work: the B4 questions that apply to your B3 answer, an estimated cost above the allocated budget, the R1 000 000 limit for ePS quotations, and what limited bidding and sole source need.
- **Create PDF** lists anything still missing and the documents to send with the signed business case (LOG 1, PGWC002, specification, and others where they apply).
- The Word template and fillable PDF stay in the folder for anyone who prefers them.

## Publishing and updating

1. Upload the files to the **CTLI-Admin** repository, keeping the folders as shown above.
2. Go to **Settings > Pages**, choose **Deploy from a branch**, select **main** and **/ (root)**, then **Save**.
3. After a minute or two, the site is live at https://connect-ctli.github.io/CTLI-Admin/.

To change a form, replace its file in its folder. Links on the access page are relative, so they keep working.

**New PMDS cycle:** in `pmds/index.html`, search for `01 April 2027` (cycle defaults), the `LISTS` line (dropdown lists), `Apr-Jun 2028` (timeframe example) and change `STORE = 'wced-pmds-obe-2027-28'` to a new name so last year's work does not load.

**Adding a form:** create a new folder with the form's `index.html`, and add a card for it in the root `index.html`.

## Contact

Marchelle Fester, [Marchelle.Fester@westerncape.gov.za](mailto:Marchelle.Fester@westerncape.gov.za)
