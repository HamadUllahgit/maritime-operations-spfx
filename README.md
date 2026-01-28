# Maritime Operations Management System

A SharePoint Framework (SPFx) solution for managing maritime enquiries, quotations, and job awards at enterprise scale.

## The Problem

A maritime logistics company needed to modernize their operations. They were tracking vessel enquiries in spreadsheets, generating quotations manually, and losing deals because of slow response times.

The challenges:

- **90,000+ vessel records** in a single SharePoint list
- SharePoint's 5,000 item threshold breaking standard views and lookups
- Multiple departments needing different views of the same data
- Sensitive pricing data being exported to Excel by unauthorized users
- No visibility into deal pipeline or status

## The Solution

Built a complete SPFx solution with 6 custom components:

| Component | Purpose |
|-----------|---------|
| Enquiry Form | Track client enquiries with searchable vessel lookups |
| Quotation Form | Generate quotes linked to enquiries |
| Job Awards Form | Manage won jobs with PM assignments |
| Ship Form | Handle 90k+ vessel database efficiently |
| Location Form | Port and location management |
| Export Blocker | Tenant-wide Excel export restriction |

## Technical Challenges Solved

### Large List Performance

Standard SharePoint breaks at 5,000 items. This system handles 90,000+.

**Approach:**
- Indexed columns on all filtered/sorted fields
- Custom lookup fields with async search (never loads full list)
- Server-side filtering before data hits the browser
- Pagination patterns for browse scenarios

### Data Security

Client needed to prevent unauthorized data exports without blocking legitimate work.

**Approach:**
- Application customizer deployed tenant-wide
- Blocks Excel export and copy operations at the UI level
- Role-based field visibility in custom forms
- Audit trail on sensitive operations

### Process Automation

Manual status updates were causing deals to fall through cracks.

**Approach:**
- Power Automate flows trigger on status changes
- Automated email notifications to relevant stakeholders
- Status progression validation (can't skip steps)
- Dashboard for pipeline visibility

## Status Workflow

```
Pending Offer → Quote Created → Offer Sent → Won/Lost
```

Each transition triggers notifications and updates related records.

## Tech Stack

- SharePoint Framework (SPFx) 1.19.0
- TypeScript
- PnP JS v3
- Power Automate
- SCSS Modules

## Results

| Metric | Before | After |
|--------|--------|-------|
| Quote creation time | 15 min | 3 min |
| Vessel lookup time | 30+ sec (timeout) | < 2 sec |
| Data export incidents | Weekly | Zero |
| Training required | 2 days | None (intuitive UI) |

## Architecture

```
/solutions
  /EnquiryForm        → Form customizer for enquiries list
  /QuotationForm      → Form customizer for quotations list
  /JobAwardsForm      → Form customizer for job awards
  /ShipForm           → Form customizer for vessels (90k+ records)
  /LocationForm       → Form customizer for ports/locations
  /DisableExport      → Application customizer (tenant-wide)
/scripts
  /deployment         → PowerShell deployment scripts
/docs
  /architecture       → Technical documentation
  /user-guide         → End user documentation
```

## Key Learnings

1. **Large lists are solvable** - SharePoint can handle 90k+ records if you design around the threshold from day one

2. **Custom forms win adoption** - Users stopped complaining about SharePoint once they had forms designed for their workflow

3. **Security at the platform level** - Application customizers let you enforce rules tenant-wide without trusting individual site configurations

---

## About Me

I'm Hamad, a Microsoft 365 & Power Platform consultant specializing in SharePoint solutions, Power Automate workflows, and enterprise-scale implementations.

- 🌐 [hamad365.com](https://hamad365.com)
- 💼 [Upwork](https://upwork.com/freelancers/hamadu)
- 📧 h@hamad365.com

---

*Note: Client details have been anonymized. This case study documents my approach and technical solutions without exposing proprietary information.*
