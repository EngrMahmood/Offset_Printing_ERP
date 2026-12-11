# Maintenance Module Revamp Plan

Prepared 11 Dec 2026. Status: **built locally 11 Dec 2026 (Phases 1 and 2), not committed or deployed.**

**Goal:** report a problem in 30 seconds, finish a job in 1 minute, and trust the downtime numbers.

---

## 1. What is happening today (live server, read-only check)

| Measure | Value |
|---|---|
| Tickets since 27 Jul 2026 | 119 |
| Never triaged ("Reported") | 58 (median age 56 days) |
| Stopped after triage ("Diagnosed") | 59 (median age 29 days) |
| Completed | 1 |
| Verified or Closed | 0 |
| Cancelled | 1 |
| Spare-part lines / vendor jobs / attachments | 0 / 0 / 0 |
| Tickets with root cause recorded | 2 |
| Machines the system shows as stopped now | 6 (for 16 to 53 days) |

**Conclusion:** people report problems (production and managers raised the complaints), but almost no ticket is ever finished. So the problem is not reporting. It is everything after it.

Consequences:

- Downtime for GTO 1A, GTO 1B, GTO 2A, GTO 2C, SM 74 and GTO 2B is still counting. If those presses have been running, the downtime and MTTR reports are wrong.
- The GTO 2C "Preventive Maintenance" plan is set to every **1 day**, has no checklist, and has raised 22 tickets.
- The GTO 1A plan has an interval of **25,920,000 impressions**, so it will in practice never fire.
- One GTO 2A plan has no checklist and carries its whole task list in the title.

*The data shows where tickets stop, not why. Confirm the reason with the maintenance engineer before building (Phase 0).*

## 2. Why it feels complicated

| Today | Count |
|---|---|
| Ticket statuses | 11 |
| Fields on the triage screen | 9 |
| Steps from report to closed | Report, Triage, Start, Save repair details, Complete, Verify, Close |
| Screens in the module | 10 templates |

A repair cannot be completed until root cause and repair action are saved in one form, then the status is changed in a second form, then a test result is needed before verify, then close.

## 3. What others do

| System | Flow | Lesson for us |
|---|---|---|
| [Odoo Maintenance](https://raw.githubusercontent.com/odoo/odoo/18.0/addons/maintenance/data/maintenance_data.xml) | 4 stages: New Request, In Progress, Repaired, Scrap | Very few stages is enough |
| [MaintainX](https://help.getmaintainx.com/complete-a-work-order) | Open, On Hold, In Progress, Done. Only a title is [documented as required](https://help.getmaintainx.com/create-a-work-order) | Ask for almost nothing up front |
| [Limble](https://help.limblecmms.com/en/articles/9827019-submitting-maintenance-requests-using-limble) | Scan a QR code, fill a short form, no account needed | Put a QR code on each press |
| [ERPNext](https://docs.frappe.io/erpnext/asset-maintenance-log) | Next due date is calculated from the completion date | Schedule PM from when it was last done |
| [Atlas CMMS](https://github.com/Grashjs/cmms) (open source) | Work orders, requests, parts, mobile app | Good reference, but see below |

**Why not install an open-source CMMS?** Atlas is a separate Java + React + Postgres + MinIO application (AGPLv3, some features commercial). It would need its own logins and would not know our machines, Item Requests or impression counts. The standby server has only 1 GB RAM. **Recommendation: keep our module and data, and rebuild the screens and workflow.**

**Common reasons these systems fail** (mostly [vendor](https://tractian.com/en/blog/why-cmms-implementations-fail-how-to-prevent-it) [articles](https://coastapp.com/blog/cmms-implementations-fail/), so treat as guidance): too many required fields, no phone-friendly screen, closing work later from a shared computer, and technicians seeing it as paperwork. I found no useful practitioner forum threads in search.

## 4. The new design

### 4.1 Four statuses

```
OPEN  ──Start──▶  IN PROGRESS  ──Done──▶  DONE  ──Approve──▶  APPROVED
                    │      ▲
                    ▼      │
                    WAITING (part / vendor / other)
```

Plus *Cancelled* for duplicates. **No triage or close steps.** One approval replaces Verify and Close.

### 4.2 What each person does

**Operator (report): 3 inputs**
1. Machine (filled in automatically from the QR code)
2. Has it stopped? Yes / No
3. What is wrong (text; photo optional)

**Engineer (work): big buttons on one page**
- **Start**: assigns the ticket to whoever pressed it.
- **Need parts** / **Need outside work**: any number of parts, and outside jobs as well, on the same ticket. Each line creates its own Item Request and shows Requested or Received. The ticket is *Waiting* until the engineer presses **Resume**.
- **Done**: *What did you do?* and *Is the machine running now?* Yes ends the downtime. No keeps the ticket open.

**Production or a manager (confirmed):** **Approve**, or **Still not fixed** to reopen it.

**Who can do what (confirmed)**

| Action | Maintenance | Manager | Production | Flexo / Graphics |
|---|---|---|---|---|
| Report a problem | Yes | Yes | Yes | No |
| Start, parts, Done | Yes | Yes | No | No |
| Approve / Still not fixed | No | Yes | Yes | No |
| Preventive plans | Yes | Yes | View | No |
| Requests screen | Yes | Yes | View | Raise and follow only |

Screens are designed for phones (confirmed). Ticket numbers are links wherever they appear.

**Approval does not hold up the machine.** Downtime and the planning block end at **Done**. *Still not fixed* reopens the ticket, and if the machine is stopped, both start again.

### 4.3 Filled in by the system, not by people

| Item | Rule |
|---|---|
| Type | From a PM plan = Preventive; machine stopped = Breakdown; otherwise Corrective |
| Priority | Stopped = Urgent; otherwise Normal. A manager can change it |
| Work time | From Start to Done, minus waiting time (editable) |
| Problem area | Tapped by the engineer on the ticket; more than one allowed |

### 4.4 How maintenance is categorised

Three separate questions, so that one list never has to answer all of them.

| Question | Values | Who sets it |
|---|---|---|
| **Type of work** (why) | **Breakdown**: machine stopped by a fault. **Corrective**: fault, machine still runs. **Preventive**: planned service. **Improvement**: upgrade or modification. | System; the reporter ticks a box for Improvement |
| **Problem area** (what) | Mechanical, Electrical, Electronic, Pneumatic, Hydraulic, Other. **One or more.** | Engineer |
| **Done by** (who) | In-house, Outside, or **both** | Engineer, on Done |

- *Predictive* is dropped from the choices: it needs condition monitoring that we do not have. No live ticket uses it.
- *Improvement* work is not a fault: it is left out of breakdown counts, repair time and repeat faults.
- Two unrelated faults on one machine should be two tickets. One fault with electrical and mechanical sides is one ticket with both areas.

### 4.5 Four screens

1. **Maintenance board** (home): *Stopped now*, *To do*, *Waiting*, *Waiting for approval*, *Approved this week*, and a large **Report a problem** button. Replaces dashboard, records list and machine board. Search and Excel export stay.
2. **Ticket**: one phone-friendly page with the buttons above, a single timeline, and details folded away.
3. **Reports**: downtime by machine, where the time went, repeat faults, PM done on time. Merges the downtime and reports pages.

4. **Preventive** (engineer and managers only): add a machine to preventive maintenance, see what is due, and **Give machine for service now**.

### 4.6 Preventive maintenance made simple

- One plan = machine, name, repeat (weekly / monthly / every N days or impressions), **duration in hours** (for example weekly cleaning, 2 to 3 hours), shift, checklist.
- Actual hours are recorded from Start to Done, so the planned hours can be corrected later.
- **Only one open ticket per plan.** If it is late it shows "Overdue 5 days"; it never piles up.
- The next date counts from when it was actually done.
- The job is a tick list with an optional note per line, then **Done**.
- On **Start**, the engineer says whether the machine is stopped for the service. Stopped time is recorded as *planned* downtime, separate from breakdowns.
- Production planning is blocked during preventive maintenance (see 4.7).
- Start with weekly and monthly checklists per press, taken from the machine manual and approved by the engineer. Daily operator cleaning checks should not create tickets.

### 4.7 Blocking production planning (confirmed)

Today the production plan already blocks a preventive plan's **due date**, as a whole shift (the one set in plan settings, day shift by default). It has no shift length in hours, so add a *shift hours* setting (12). Gaps to close:

| Case | New rule |
|---|---|
| Due date coming | Take only the plan's **hours** out of that shift. Shifts are **12 hours**: a 3-hour cleaning leaves 9 of 12, so 30,000 of 40,000 impressions |
| Service overdue | Keep warning the planner and block the next date agreed with the engineer, not a date in the past |
| Machine actually stopped for preventive or improvement work | Block from the moment of **Start** until **Done**. The engineer gives an expected return date; if it passes, the block continues |
| Jobs already planned in a blocked slot | Return to the pool on recalculation, with a notice to the planner |
| Planner adds a job by hand | Refuse a blocked slot and say why (today the manual add does not check this) |
| Impression-based plans | They have no date: block once the engineer starts the work |

Improvement work that stops a machine blocks planning the same way.

**A breakdown also blocks planning (confirmed)**, from the report until Done.

### 4.8 How an Item Request is shown

**On the maintenance ticket**, one card per request: request number (`IR-MNT-…` for parts, `IR-SRV-…` for outside work), item and quantity, a progress line (Submitted → Approved → In procurement → Received), and PO number and supplier when known. All of it is read from Supply Chain.

**In Supply Chain**, the request stays in the normal Item Requests screens and approval flow. Today a maintenance request carries only "Spare part for maintenance record MNT-…". Add:

- a link back to the maintenance ticket
- the fault text in *Description / purpose*
- an **Urgent: machine stopped** marker
- the suggested vendor for outside work

Rejected and Needs Revision must show clearly on the ticket, so the engineer can act on them.

**Fields added to the request (confirmed):** part number, photo, needed-by date. Part number and attachment already exist on Item Requests; *needed by* is a new field in Supply Chain.

### 4.9 New part or service

| | New part | Repair / outside service |
|---|---|---|
| Engineer presses | **Need a new part** | **Need repair / outside service** |
| Request type | MNT (`IR-MNT-…`) | SRV (`IR-SRV-…`) |
| Used for | Buying an item | Outside company's work, including repairing an existing part |
| Progress | Submitted, Approved, In procurement, Received | Submitted, Approved, Code opening / PO, Vendor working, Returned |

**Services also need an SKU and code opening (confirmed).** So a service request keeps those steps as today, and adds sent-out and returned dates: Submitted, Approved, Code opening / PO, Vendor working, Returned.

### 4.10 Requests raised outside maintenance

The live system has 123 MNT and 25 SRV requests (mostly raised by the Imran Ali and Flexo users), while maintenance tickets have no spare-part or service lines. So these are raised directly in Supply Chain and are not connected to any repair. Let the engineer **link an existing request** to a ticket, so cost and waiting time are counted.

### 4.11 Requests without a ticket

Maintenance gets a **Requests** screen with a *New request* block: **Need a new part** or **Need repair / outside service**. Machine and ticket are optional; purpose is required when there is no ticket. The request goes into the normal Supply Chain flow with department Maintenance. The same screen lists all maintenance requests with their status.

### 4.12 Maintenance and production services (confirmed)

| Request type | Raised from |
|---|---|
| Maintenance Item / Spare Part (MNT) | Maintenance only |
| Maintenance Service (SRV, renamed from "Service") | Maintenance only |
| **Production Service (PSRV, new)** | Supply Chain, as today |

- The Supply Chain *new request* form stops offering MNT and SRV, with a note pointing to Maintenance > Requests. The server rejects them too.
- Existing requests keep their type and can still be edited, approved and bought.
- The form asks plainly: **work on a machine or its parts = maintenance; work for the product or a job = production.**
- Choosing Production Service with words such as repair, service, roller or bearing in the title shows a warning (not a block). The Supply Chain reviewer can reject with "raise through Maintenance".

**Checked on 11 Dec 2026** with a throwaway test on a temporary database: MNT and SRV were refused from the Supply Chain form, PSRV was accepted and numbered `IR-PSRV-2026-0001`, editing an old SRV request still worked, and maintenance could still create SRV requests. With knife sharpening counted as production, the warning words would appear on 10 of the 25 real service requests: all 9 machine repairs and 1 epoxy plate service, and none of the knife sharpening, taffeta roll or wooden die requests.

**Limit:** the system cannot know what the work is. Someone can still pick Production Service for a repair.

**Access (confirmed):** Flexo (storekeeper) and Graphics get *requests only* access, given when the Requests screen goes live and before the block is switched on.

**Confirmed:**

- **Knife sharpening is a production service**, raised in Supply Chain.
- **Blades, slitting knives, Teflon pipe and tape are consumables.** In future raise them as *Consumable* (CON) in Supply Chain. The 4 old requests are left as they are.

## 4A. Existing data (confirmed: remove from view and start fresh)

**Old maintenance data is not shown anywhere.** The team starts with an empty board at go-live. The records stay in the database and backups, hidden; permanent deletion only if you ask for it.

| Data | At go-live |
|---|---|
| All tickets (119 on 11 Dec 2026), open or not | Hidden: board, machine history, reports, exports, direct links, reminders and old notifications. No archive screen |
| Downtime, including the 6 open ones | Hidden with its ticket; open ones are closed so they never count |
| Google Sheets maintenance tabs (records, spares, service jobs, downtime) | Cleared of old rows, otherwise the old data stays visible there |
| Preventive plans (5) | Hidden and switched off, so planning stops blocking for them. New plans entered fresh with repeat, hours and checklist |
| Item Requests (MNT and SRV) | **Left exactly as they are** |
| Machines, users, fault categories | Kept |

Steps: full database backup, dry run showing the counts, your approval, then a guarded script. Hiding can be undone. New ticket numbers continue from the old sequence so no number is used twice.

## 5. Phases

| Phase | Content | Size |
|---|---|---|
| **0. Prepare** | Talk to the engineer. Switch off the GTO 2C daily plan. Prepare the new preventive plans. Old data is hidden at go-live (4A). | Small |
| **1. Simple flow** | 4 statuses, Report and Done forms, new board and ticket page, phone layout, one open PM ticket per plan, Improvement type, planning block | Large |
| **2. Parts and vendors** | One-step "Need a part" and "Outside repair", "Part arrived" flag | Medium |
| **3. Ease of use** | QR label per machine, one daily summary instead of repeated reminders, merged reports page | Medium |
| **4. Later, only if used** | Common-fix shortcuts, machine history page, cost reports | Small |

**Existing data is kept** (see 4A).

## 6. How we will know it works (proposed targets, 30 days after Phase 1)

- 80% of breakdown tickets marked Done within 7 days
- Done tickets approved within 2 working days
- No ticket left untouched for more than 1 working day
- No machine shown as stopped when it is running
- 90% of due PM jobs done on time

## 7. Decisions

| Question | Decision |
|---|---|
| Breakdown blocks planning | Yes |
| Approval after Done | Yes: Approve or Still not fixed, by production and managers |
| Who can press Done | Maintenance and managers |
| Phones on the floor | Yes |
| Old data | Not shown anywhere; start fresh |

**Auto-approval (confirmed):** a Done ticket that nobody acts on is approved automatically after 3 days.
