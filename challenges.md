# Technical Challenges & Solutions

## Challenge 1: 90,000+ Item List Performance

### The Problem

SharePoint Online has a list view threshold of 5,000 items. Beyond this:
- Standard views timeout or fail
- Lookup columns stop working
- Filters become unreliable
- Users see endless loading spinners

The Ships list had 90,000+ records and growing.

### What Didn't Work

- **Standard lookup columns** - Timeout on form load
- **Indexed views without filters** - Still hit threshold
- **Client-side filtering** - Loading 90k items crashed browsers

### The Solution

**1. Index Everything Used in Queries**

Before the list grew large:
```
Ship Name (Title) → Indexed
IMO Number → Indexed  
Ship Type → Indexed
Modified → Indexed
```

**2. Custom Async Lookup Component**

Replaced standard lookups with a search-as-you-type component:

- User must type 3+ characters
- REST call with server-side $filter
- Returns max 50 matching results
- Never loads full list

**3. Filtered Views Only**

No view in the system shows "All Items". Every view has:
- An indexed column filter
- A reasonable scope (e.g., "Modified in last 30 days")

### Result

Vessel lookups went from 30+ second timeouts to under 2 seconds.

---

## Challenge 2: Preventing Data Exports

### The Problem

Sales team was exporting pricing data to Excel and sharing it externally. Standard SharePoint permissions don't prevent export once someone has read access.

### What Didn't Work

- **Information Rights Management (IRM)** - Too restrictive, broke legitimate workflows
- **Sensitivity labels** - Required E5 licenses client didn't have
- **"Just tell them not to"** - They kept doing it

### The Solution

**Application Customizer deployed tenant-wide**

Created an SPFx application customizer that:
1. Runs on every SharePoint page
2. Detects export buttons and "Copy" commands
3. Hides/disables them for non-admin users
4. Checks user group membership for exceptions

**Key code pattern:**
- `onInit()` checks user permissions
- If not in admin group, inject CSS to hide export UI
- Also intercepts Ctrl+C on certain list views

### Result

Zero data export incidents since deployment. Management retained export access for legitimate reporting.

---

## Challenge 3: Form Adoption

### The Problem

Previous SharePoint forms were clunky. Users hated them and found workarounds (back to spreadsheets).

### What Didn't Work

- **Out-of-the-box forms** - Too generic, wrong field order
- **PowerApps** - Performance issues with large lookups
- **Telling users to adapt** - They didn't

### The Solution

**Custom SPFx Form Customizers**

Built forms that matched exactly how users thought about their work:
- Fields in logical order (not alphabetical)
- Smart defaults (e.g., today's date, current user)
- Conditional fields (show/hide based on status)
- Inline validation with helpful messages
- Large lookup fields that actually worked

**User research:**
- Shadowed sales team for a day
- Documented their actual workflow
- Built forms around their process, not SharePoint's structure

### Result

Zero training required. Users started using the system on day one. Quote creation dropped from 15 minutes to 3 minutes.

---

## Challenge 4: Status Workflow Integrity

### The Problem

Enquiries have a status flow: Pending → Quote Created → Sent → Won/Lost

Users were skipping steps, marking things "Won" without ever sending a quote. Reporting became meaningless.

### What Didn't Work

- **Training** - Forgotten within a week
- **Column validation** - SharePoint's built-in validation too limited
- **Honor system** - No honor

### The Solution

**Form-level validation + Power Automate enforcement**

In the form customizer:
- Status dropdown only shows valid next states
- Can't jump from "Pending" to "Won"
- Required fields enforced per status

In Power Automate:
- Flow triggers on status change
- Validates the transition is legal
- If invalid, reverts and notifies user

### Result

100% workflow compliance. Reports now reflect reality.

---

## Key Takeaways

1. **Design for scale from day one** - Adding indexes after you hit 5,000 items is painful

2. **Security through UI, not just permissions** - Sometimes you need to remove the button, not just the permission

3. **Build for users, not for SharePoint** - The best architecture means nothing if people won't use it

4. **Automate the rules** - Humans forget policies, Power Automate doesn't
