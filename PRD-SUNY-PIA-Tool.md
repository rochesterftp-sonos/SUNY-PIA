# PRD: SUNY Teams Calling PIA Configuration Tool

## Context

SUNY campuses currently use an Excel workbook to configure their Microsoft Teams Phone migration costs. A SUNY rep walks each campus through the workbook on a call, filling in quantities across multiple tabs (TeamsCalling, TeamsHandsets, MTR). A "PIA Generator" tab auto-calculates totals from the other tabs. Then the data must be manually transferred into a Word document (the official PIA Request Form) for signature.

This tool replaces that manual Excel + Word workflow with a single-page React web app that mirrors the workbook tabs, auto-calculates all totals using the same formulas, and generates the exact PIA Word document with one click.

## Architecture

- **Single-page React app** (`.html` file with inline JS/CSS)
- **No backend** — all logic runs client-side
- **Libraries loaded from CDN:**
  - React 18 + ReactDOM
  - Tailwind CSS (utility classes)
  - docx (npm `docx` package via CDN) for Word document generation
  - FileSaver.js for download trigger
- **Save/Load** — export/import campus configs as JSON files

## File to Create

`/sessions/practical-dazzling-mccarthy/mnt/SUNY-PIA/suny-pia-tool.html` — single self-contained HTML file

## UI Layout

### Header
- SUNY logo area + "SUNY Shared Calling Services — PIA Configuration Tool"
- Campus name input field (e.g., "SUNY FMCC")
- Save Config (JSON download) / Load Config (JSON upload) buttons

### Tab Navigation (mirrors Excel)
4 tabs: **Teams Calling** | **Teams Handsets** | **MTR** | **PIA Summary**

---

### Tab 1: Teams Calling

**General Section**
| Field | Input Type | Default |
|---|---|---|
| Current PBX or UC System | Text input | (blank) |
| PBX co-existing with AudioCodes? (Yes/No) | Toggle/Select | Yes |
| Total users across all Voice Systems | Number | 0 |
| Users moving to Teams | Number | 0 |

**Number of Users Section**
- Description text (from Excel A13)
- Number of Users → number input (maps to B14)
- Non-Recurring Setup Fee → **auto-calculated**: `IF(users<=500, 3019*2, IF(users<=2000, 4311.94*2, IF(users<=10000, 8623.9*2, 12935.8*2)))`
- Total Monthly User Costs → **auto-calculated**: `users * 2.91`

**Analog Section**
- Description text (from Excel A19)
- Number of analog lines → number input (B20)
- Wiring locations with fewer than 72 ports → number input (B21)
- Wiring locations greater than 72 ports → number input (B22)
- Non-Recurring Setup Fees → **auto**: `(B21*862.39)+(B22*2285.33)`
- Total Monthly Analog Costs → **auto**: `B20*2.91`

**SIP Services Section**
- Description text (from Excel A27)
- Users & Analog Lines → **auto**: `users + analog_lines`
- Toll Free Numbers → number input (B29)
- Total Monthly SIP Service Costs → **auto**: `(ROUNDUP(SUM(users+analog)/10)*10 + tollFree*2) * 1.11`

**Reserved DIDs Section**
- Description text (from Excel A33)
- Reserved DIDs → number input (B34)
- Total Monthly Reserved DIDs Charge → **auto**: `B34 * 0.25`

**AudioCodes Professional Services Section**
- Description text (from Excel A39)
- Resident Engineer Hours → number input (B40), default 40
- Resident Engineer Cost → **auto**: `hours * 285`

**E911 Consulting Services Section**
- Description text (from Excel A45)
- 4 bundle options (Small/Medium/Large/Extra Large) → number inputs (B46-B49)
- E911 Consulting Service Cost → **auto**: `B46*1425 + B47*2850 + B48*5700 + B49*9975`

**Branch Survivability Section**
- Number of Survivable Branch Appliances → number input (B54)

**On Premise SBC Section**
- Number of local physical SBCs → number input (B58)

**Summary Bar (always visible on this tab)**
- Total Non-Recurring Costs → formula: `IF(coexist=="Yes", NR_setup+analog_NR+engineer+e911+(1293.58*2)+(sba*3019)+(sbc*3019), NR_setup+analog_NR+engineer+e911+(sba*3019)+(sbc*3019))`
- Total Monthly Recurring Costs → formula: `monthly_users + monthly_analog + monthly_sip + monthly_dids + (sba*344.96)`

---

### Tab 2: Teams Handsets

Table with columns: **Product** | **Unit Price** | **Qty** (input) | **Extended Price** (auto)

| SKU | Product Description | Unit Price |
|---|---|---|
| TEAMS-C455HD-DBW | Teams C455HD IP-Phone PoE GbE black with integrated BT and Dual Band Wi-Fi (PoE) (Teams Native) | $321.32 |
| EXPANSION_UNIT | Expansion Unit with 5" Color Touch LCD For Teams C455HD | $167.96 |
| TEAMS-C430HD | Teams C430HD IP-Phone PoE GbE with external power supply black (Teams Native) | $197.18 |
| TEAMS-C436HD | Teams C436HD IP-Phone PoE GbE black | $268.25 |
| TEAMS-C470HD-DBW | Teams C470HD Total Touch IP-Phone PoE GbE with integrated BT and Dual Band Wi-Fi | $250.26 |
| IP405HDEPSG | 405HD IP-Phone PoE GbE with external power supply black (Generic SIP) | $105.33 |
| IP425HDEPSG | 425HD IP-Phone PoE GbE black with external power supply black (Generic SIP) | $163.13 |
| IPP-PS-WR-US-L-10 | External Power Supply for IP405HDEPSG and IP425HDEPSG (Pack of 10) | $80.01 |
| IPP-PS-2AWR-US-L-10U | External Power Supply for C430, C436, C455 and C470 (Pack of 10) | $108.98 |

**Footer Totals:**
- Total Phones Needed → `SUM(all qty)`
- Total Expansion Units Needed → `qty of EXPANSION_UNIT`
- Total Phone Cost → `SUM(each unit_price * qty)`

---

### Tab 3: MTR (Microsoft Teams Rooms)

Table with columns: **Product** | **Unit Price** | **Qty** (input) | **Extended Price** (auto)

| SKU | Product Description | Unit Price |
|---|---|---|
| RX-15-B01 | RX15 meeting space USB Speaker accessory | $197.73 |
| TEAMS-RX-PANEL | RX-PANEL Touch Scheduler for Microsoft Teams Rooms | $411.24 |
| RXV200-B20 | RXV200 Bundle 20 (RX-PAD, RXVCAM50-M, RX15 Audio) | $2,295.27 |
| RXV200-B40 | RXV200 Bundle 40 (RX-PAD, RXVCAM50-M, RX40 Audio) | $2,916.07 |
| RXV200-B70 | RXV200 Bundle 70 (RX-PAD, RXVCAM70, RX40 Audio) | $4,640.51 |
| RXV200-B360 | RXV200 Bundle 360 (RX-PAD, RXVCAM360 Camera+Audio) | $2,623.61 |
| TEAMS-RXV81 | Teams RXV81 Video Collaboration Bar (MTRfA) with remote | $957.34 |
| TEAMS-RXV81-B10 | Teams RXV81 Bundle 10 with RX-PAD Room Touch Controller | $1,306.59 |
| RXVCam10-CC | Standalone RXVCam10-CC | $259.39 |
| RXVCam70 | Standalone RXVCam70 | $1,715.12 |
| RXVCam50-M | Standalone RXVCam50-M | $447.54 |
| RXVCam360 | Standalone RXVCam360 | $909.32 |
| MTR-PRO-SVC | One-Time Remote Professional Services for MTR Setup (10 hours) | $3,313.69 |

**Footer:**
- Total MTR Cost → `SUM(each unit_price * qty)`

---

### Tab 4: PIA Summary (auto-generated, read-only)

This tab mirrors the "PIA Generator" sheet. All values are pulled from Tabs 1-3. No user input on this tab.

**Professional Services (One-Time)**
- Row: description + One Time Price = `total_non_recurring_from_tab1 + (MTR_pro_svc_qty * 3313.69)`

**Recurring Services Table**
| Service Component | Unit Price (monthly) | # Months | User/Port Qty | Annual Price |
|---|---|---|---|---|
| Microsoft Teams/SBC Calling per user | $2.91 | 12 | (from Tab 1 users) | auto |
| Analog Ports | $2.91 | 12 | (from Tab 1 analog lines) | auto |
| Survivable Branch Appliance/month | $345.18 | 12 | (from Tab 1 SBA count) | auto |
| SIP voice calling | $1.11 | 12 | (from Tab 1 users+analog) | auto |
| Toll Free Numbers | $2.225 | 12 | (from Tab 1 toll free) | auto |
| Reserved DID | $0.25 | 12 | (from Tab 1 reserved DIDs) | auto |
| International Calling | See rate sheet | — | — | — |

**Handsets Table** — pulls SKU, unit price, qty, extended price from Tab 2

**MTR Devices Table** — pulls SKU, unit price, qty, extended price from Tab 3

**Project Totals**
- Total (Amount Funded) = `SUM(all one-time prices)`
- Annual Costs = `SUM(all annual recurring)`

**"Generate PIA Document" button** — prominent, bottom of tab

---

## Word Document Generation

When the user clicks "Generate PIA Document", the app creates a `.docx` file that exactly matches the uploaded PIA Request Form template:

1. **Header** — SUNY logo (embedded as base64 in the app) + "Participating Institution (PI): {campus_name}"
2. **Program Description** section — static boilerplate text (from the template)
3. **Responsibilities** section — static boilerplate (AudioCodes, Spectrotel, SUNY, PI)
4. **PI Agreement** section — static boilerplate with numbered items
5. **Service Annual Fees** section:
   - Professional Services row (one-time price from PIA summary)
   - Recurring services table (from PIA summary)
   - International Calling row
   - Teams Handsets table (from PIA summary, only rows with qty > 0)
   - MTR Devices table (from PIA summary, only rows with qty > 0)
   - Project Totals row
6. **PIA Term** section — static boilerplate
7. **PI's Contact Persons** — blank fields for Technical Coordinator + Administrative Coordinator
8. **Payment** section — static boilerplate
9. **Authorized Signatory** — blank signature fields
10. **Directions** section — static boilerplate

The Word doc uses the `docx` library (loaded via CDN). All static text is hardcoded in the JS. Dynamic values come from the app state. The SUNY logo will be extracted from the uploaded DOCX and embedded as base64.

## Excel Upload → Instant PIA Generation

The tool supports a fast-path workflow for campuses that already have a completed Excel workbook:

1. **"Upload Excel" button** — prominent in the header alongside Save/Load Config
2. User selects a completed `.xlsx` workbook (the same format as `Teams Calling SUNY FMCC BUDGETARY WORKSHEET`)
3. The app uses **SheetJS (xlsx)** loaded from CDN to parse the workbook client-side
4. It reads all three data tabs and maps cell values to the app's fields:
   - **TeamsCalling tab** — campus name, PBX info, user counts, analog lines, toll-free numbers, reserved DIDs, engineer hours, E911 bundles, SBA count, SBC count
   - **TeamsHandsets tab** — quantity for each handset SKU
   - **MTR tab** — quantity for each MTR product SKU
5. All fields populate instantly, auto-calculations fire, and the PIA Summary tab updates
6. User can review/adjust any values, then click **"Generate PIA Document"** to produce the Word doc

**Cell Mapping:** The parser reads from the same cell references defined in the formula sections above (e.g., B14 for number of users, B20 for analog lines, etc.). SKU quantities are matched by row position in the handset and MTR tables.

**Error Handling:**
- If the uploaded file doesn't match the expected workbook structure, show a clear error message identifying what's wrong (e.g., "Missing 'TeamsCalling' sheet")
- If individual cells are empty or unexpected, default to 0 for numbers and blank for text, and highlight those fields for user review

This enables a **one-click workflow**: upload Excel → review summary → generate PIA document.

---

## Save/Load Configuration

- **Save**: Serializes all input values to a JSON file named `{campus_name}_config.json` and triggers a download
- **Load**: User selects a JSON file, app populates all fields from the loaded config

## Implementation Steps

1. Extract the SUNY logo from the uploaded DOCX for embedding
2. Build the single HTML file with:
   - React app with tab navigation
   - All product catalogs as JS constants
   - All formula logic as computed values
   - docx generation function matching the PIA template exactly
   - Save/Load JSON functionality
   - Excel upload and parsing via SheetJS (xlsx) from CDN
3. Map Excel cell references to app state fields (document the mapping)
4. Verify all formulas match the Excel workbook
5. Test Word document output against the template

## Verification

- Open the generated HTML in a browser
- Fill in sample data matching the FMCC worksheet values
- Confirm all auto-calculated fields match the Excel outputs
- Generate the Word document and compare against the uploaded PIA form
- Test Save/Load roundtrip
- **Upload the FMCC budgetary worksheet**, confirm all fields populate correctly, and generate the PIA doc from the imported data
