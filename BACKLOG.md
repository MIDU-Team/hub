# Hub backlog – agreed with the owner, not built yet

Read this before starting a new category. Items are removed once they are built and checked.

## HR category → project cost
- Every employee working on a project (e.g. ASP) is charged to that project's cost (OPEX), by cost center.
- The cost screens show it **by department**, split into the **three kinds of workers** (owner, 29 Nov 2026):
  1. **MIDU employees** – own staff (payroll, GOSI, Iqama). Some are **under another sponsor** (kafala with another company) and are **paid in cash**.
  2. **Rented manpower** from a supplier (e.g. **Marah**) – cost = supplier rate / invoice.
  3. **Drivers / operators / technicians that come with rented equipment** – their cost is inside the equipment rent; never charge them again as manpower (link them to the equipment).
- Each **department has its own list of employees** (department is a required field; each department filters its own list).
- Show how each employee is paid: **bank transfer** or **cash**.
- Today `emps` only has `no, iqama, name, dept, site`. HR is filling the workbook "MIDU Hub - HR data to fill (English / Arabic).xlsx" (owner's OneDrive › MIDU Logistics (Claude) › HR): Employees (staff type, supplier, rented equipment, sponsor, dates, status, Iqama expiry, biometric No.), MIDU staff cost (earnings, company costs, payment method, bank/IBAN, overtime, employee deductions, net salary), Suppliers, Rental staff rates, Shifts, Public holidays, Leave types/balances, Biometric devices, Assets with staff, Vehicles, Accommodation, Who lives where, HR users, Questions. Columns sit on row 3 (Arabic file: English key on row 4), data from row 6, row 5 = example ("e.g." / "مثال:"). Build the import from this layout.

## HR – payroll and payslips (owner, 29 Nov 2026)
- **HR types the monthly payroll in the Hub** (not an Excel upload): per MIDU employee per month – basic, housing, transport, food, phone, site, other allowances, overtime hours × rate, GOSI employee share, absence/late, advance/loan, other deductions → net salary; company costs (GOSI company share, medical, Iqama/visa fees) for project cost. "Copy from previous month".
- **Payslip in English and Arabic** (one bilingual page, MIDU logo), print / PDF one or all of a month; cash-paid staff sign a "cash received" line.
- **Employees also see their own payslips** in the Hub ("My payslips"), only their own; salaries visible only to HR / Finance (+ admin).
- Payslips only for MIDU employees (rented manpower is paid by the supplier).

## HR – project HR administrator workspace (owner, 29 Nov 2026)
- Each project has an HR administration person; at **ASP: Safwan Almohamadi**. He works from many Excel sheets today; give him a workspace in the HR category (new role, e.g. `hradmin`, limited to his project).
- **Permits** requested by department managers, prepared by him, tracked with status and expiry:
  - Project employee ID (badge) for the project
  - Car entry permit for the site
  - Car entry permit for KAEC
  - Employee lists for the **ASP / CEER KAEC exemption** (columns today: Project, Work area, Company, Full name, Nationality, Date of birth, Age, Occupation, Iqama No., Iqama expiry, Remarks).
- **Project timesheet** (today `HR/Staff/Timesheet.xlsx` + `Attendance Entry.xlsx`): monthly grid per worker (name, company, salary type, profession, Iqama, zone, area, day codes 1–31), daily log (status code, regular / OT hours, present / absent / leave), overtime log with reason and approver, employees per zone, exited workers, movements, monthly summary (present days, absences, annual / sick / unpaid leave, exit re-entry, holidays, regular and OT hours, attendance %). He **sends the ASP timesheet to Kaid, the HR Manager** → submit / approve flow in the Hub. Reuse the Hub's biometric attendance where it already has punches.
## Project cost – follow-up
- Return to supplier, asset cost moves and the vehicles/equipment/property register are built (Update 78).
- Owner to import the Power Apps rental lists (Excel) when they are activated, then check every item has a cost center.
- Confirm the store → project mapping used to suggest the receiving project for asset transfers: ASP Store → ASP, Madina Store → MED (`WH_PROJ`). Riyadh Store → RUH-GEN (added 27 Nov 2026, temporary). Owner will confirm all cost centers with Finance – then update `CC` in index.html.

## Procurement – offered, not confirmed
- Procurement user guide (EN/AR) in User guides.
- PO line prices taken from each quotation (today they are spread from the PR estimate).
- Supplier register (when Procurement is set up).
