# Architecture Overview

## System Design

```
┌─────────────────────────────────────────────────────────────────┐
│                     SharePoint Online                            │
├─────────────────────────────────────────────────────────────────┤
│                                                                  │
│  ┌──────────────┐  ┌──────────────┐  ┌──────────────┐          │
│  │  Enquiries   │  │  Quotations  │  │  Job Awards  │          │
│  │    List      │──│    List      │──│    List      │          │
│  └──────────────┘  └──────────────┘  └──────────────┘          │
│         │                                                        │
│         │ Lookup                                                 │
│         ▼                                                        │
│  ┌──────────────┐  ┌──────────────┐  ┌──────────────┐          │
│  │    Ships     │  │   Clients    │  │  Locations   │          │
│  │  (90k+ items)│  │    List      │  │    List      │          │
│  └──────────────┘  └──────────────┘  └──────────────┘          │
│                                                                  │
├─────────────────────────────────────────────────────────────────┤
│                     SPFx Components                              │
│                                                                  │
│  ┌─────────────────────────────────────────────────────────┐   │
│  │              Form Customizers (x5)                       │   │
│  │  • Custom UI for each list                              │   │
│  │  • Async lookups for large lists                        │   │
│  │  • Validation logic                                     │   │
│  └─────────────────────────────────────────────────────────┘   │
│                                                                  │
│  ┌─────────────────────────────────────────────────────────┐   │
│  │           Application Customizer (x1)                    │   │
│  │  • Tenant-wide deployment                               │   │
│  │  • Disables export/copy functionality                   │   │
│  └─────────────────────────────────────────────────────────┘   │
│                                                                  │
├─────────────────────────────────────────────────────────────────┤
│                     Power Automate                               │
│                                                                  │
│  • Status change notifications                                   │
│  • Quote generation triggers                                     │
│  • Assignment notifications                                      │
│                                                                  │
└─────────────────────────────────────────────────────────────────┘
```

## Data Model

### Core Relationships

```
Enquiry (1) ──────── (many) Quotations
    │
    └── (1) Client
    └── (1) Ship ────── (1) Ship Type
    └── (1) Location
    
Quotation (1) ──────── (0..1) Job Award
    │
    └── (1) Project Manager
```

### List Indexing Strategy

For the Ships list (90,000+ items), these columns are indexed:

| Column | Why Indexed |
|--------|-------------|
| Title (Ship Name) | Primary search field |
| IMO Number | Unique identifier lookups |
| Ship Type | Filtered views by category |
| Modified | Recent items queries |

**Rule:** Any column used in a filter, sort, or lookup MUST be indexed before the list exceeds 5,000 items.

## Component Details

### Form Customizers

Each form customizer follows this pattern:

```
/src
  /components
    MainForm.tsx        → Parent component
    FieldGroup.tsx      → Reusable field sections
    AsyncLookup.tsx     → Large list lookup component
  /services
    ListService.ts      → PnP JS data operations
    ValidationService.ts → Business rules
  /models
    IFormData.ts        → TypeScript interfaces
```

### Large List Lookup Pattern

Standard SharePoint lookups fail on large lists. Custom async lookup:

1. User types minimum 3 characters
2. Component calls REST API with $filter
3. Only matching items returned (never full list)
4. Results rendered in dropdown
5. Selection stored as ID + Title

### Export Blocker

Application customizer that:

1. Loads on every page in the tenant
2. Detects export/copy UI elements
3. Disables or hides them based on user permissions
4. Logs blocked attempts (optional)

## Deployment Architecture

```
App Catalog
    │
    ├── EnquiryForm.sppkg
    ├── QuotationForm.sppkg
    ├── JobAwardsForm.sppkg
    ├── ShipForm.sppkg
    ├── LocationForm.sppkg
    └── DisableExport.sppkg (tenant-wide)
    
Site Collection
    │
    ├── Lists with form customizer associations
    └── Power Automate flows (site-scoped)
```

## Security Model

| Role | Permissions |
|------|-------------|
| Sales Team | Create/edit enquiries and quotations |
| Operations | View all, edit job awards only |
| Management | Full access + export (bypasses blocker) |
| External | No access |

Security enforced at:
- SharePoint list permissions (primary)
- Form-level field visibility (secondary)
- Application customizer (export prevention)
