# Government First (Call 2): Urban Solutions Challenge
## Application draft: GridMats × PotHoleRaja

> **Status:** Draft for you to edit. Items in `[[double brackets]]` need your real figures. I could not open the official portal from my session, so check every field name and word limit against the live form before you paste anything in.

---

### 0. Key facts (from press coverage, so confirm on the portal)

| Item | Detail |
|---|---|
| Run by | Dept. of IT/BT & e-Governance, Govt. of Karnataka (Startup Karnataka), with Brigade REAP |
| Tracks | **Track 1: Urban Sustainability Solutions** (15 problem statements, with REAP) · **Track 2: G2C / G2B** (8 statements: Home, Urban Development, Food & Civil Supplies, Greater Bengaluru Authority, KITS) |
| Themes (Track 1) | Urban connectivity / mobility · Air quality & environmental resilience · Water, waste & circularity · Housing & built environment · Future of Bengaluru & Karnataka's cities · Clean mobility |
| Benefit | Pilot work order of up to **₹25 lakh** (subject to committee approval), plus regulatory-sandbox testing |
| Opened | 7–8 Dec 2026 |
| **Deadline** | **22 Dec 2026, 5 pm** (Call 2 notice). One report says 24 Dec for the REAP challenge. **Plan for the 22nd.** |
| Shortlist / jury | Shortlist about 5 Jan 2027 · Jury pitch about 12 Jan 2027 · Bengaluru Sustainability Summit 13 Jan 2027 |
| Likely eligibility (from Call 1, unconfirmed for Call 2) | Independent entity, not a subsidiary or spin-off · Solution at **TRL 7+** (already validated in a real operating environment) · DPIIT / Karnataka startup registration |

---

### 1. Which problem statement to pick

Open the 15 Track-1 and 8 Track-2 statements on the portal and pick **one** that mentions any of: *road condition, potholes, pavement, asset monitoring, waterlogging / urban flooding, road safety, infrastructure maintenance, data for civic decision-making.*

Order of preference:
1. **A Greater Bengaluru Authority (GBA) statement on roads or potholes (Track 2).** This is the most direct fit for PotHoleRaja + GridMats.
2. **Track 1, "Urban connectivity" or "Future of cities".** Pitch it as climate-resilient, data-driven road maintenance.
3. **Track 1, "Environmental resilience".** Use GridMats' flood, rainfall and moisture sensing for waterlogging early warning.

**Entity question:** check whether you may apply as one entity with the other as an execution partner. My recommendation is to apply under whichever company has DPIIT recognition and the stronger operating track record, and to name the other company as the field-execution partner.

---

### 2. Startup profile (fields to fill)

- Legal name: `[[ ]]` · CIN / LLPIN: `[[ ]]` · Incorporation date: `[[ ]]`
- DPIIT recognition no.: `[[ ]]` · Karnataka Startup Cell reg. (if any): `[[ ]]`
- Registered office (Karnataka address helps): `[[ ]]`
- Founders and team (names, roles, years in infrastructure / civil / IoT): `[[ ]]`
- Website / demo link: `[[ ]]` (the GridMats live monitor dashboard can serve as the demo)
- Revenue FY25-26: `[[ ]]` · Funding raised: `[[ ]]`

---

### 3. Solution summary (about 100 words)

> **GridMats × PotHoleRaja: Detect → Predict → Repair.**
> Bengaluru's roads fail where nobody is watching: under water ingress, heat and heavy-axle vibration. GridMats embeds low-cost IoT sensors in and beside the pavement. They measure sub-surface moisture, temperature, vibration, rainfall and flood levels, and stream the readings to a live map dashboard. These signals flag stretches likely to fail **before** potholes form. PotHoleRaja then carries out rapid, durable repairs with GPS-tagged before/after evidence. Together they turn reactive complaint-driven patching into predictive, accountable road maintenance for GBA and ULBs.

---

### 4. Problem understanding (about 200 words)

- Potholes and road failure in Bengaluru are recurring, politically visible and costly. The city repeatedly runs deadline-driven pothole drives after the monsoon, and the same stretches fail again within months.
- The root cause is mostly **water**: poor drainage and sub-surface moisture weaken the base layer, then traffic loads break the surface.
- Today's process is **reactive**. Complaints come in (Fix My Street / Sahaaya), crews patch, there is no verification of repair quality, and the road fails again.
- Authorities have **no continuous condition data**, so they cannot prioritise budgets, hold contractors to defect-liability periods, or plan ahead of the monsoon.
- Citizens lose time and fuel and get injured; the city loses money on repeat patching.

`[[Add 1–2 hard numbers you trust, e.g. potholes reported in your pilot area or repair cost per m², with source]]`

---

### 5. The solution and how it works (about 300 words)

**a. Sense (GridMats hardware):** Ruggedised sensor nodes at high-risk spots measure:
moisture · temperature · humidity · vibration (traffic load) · rainfall · flood / waterlogging · CO₂ · ambient light. The data goes over `[[GSM / LoRa / NB-IoT]]` to the cloud.

**b. See (GridMats Monitor dashboard):** A live dashboard with site maps, KPI cards, trend charts and a readings table. It can be filtered by site or ward, and the data can be exported for GBA engineers. It already runs live: `[[dashboard URL]]`.

**c. Predict:** Rules and threshold alerts (to be extended with ML) flag stretches at risk: sustained high sub-surface moisture plus heavy vibration, ponding after rain, or thermal stress. They also produce a ward-level **Road Risk Index** for maintenance planning.

**d. Repair (PotHoleRaja):** Rapid-response crews repair flagged or reported potholes using `[[your material / method, e.g. cold-mix / infra-red / jet-patching]]` within an SLA of `[[X hours]]`. Each repair is geo-tagged with before and after photos, area, depth and material, so it can be audited.

**e. Verify:** Sensors at repaired spots confirm whether the fix holds through rain cycles. This gives objective data for contractor accountability and defect-liability enforcement.

**What is new:** Most offerings either detect (camera or AI survey apps) or repair (contractors). This one closes the loop with **sub-surface, continuous, pre-failure** data and **verified** repairs.

---

### 6. Maturity and traction (critical for TRL 7+)

- TRL: `[[7 / 8 / 9]]`. Justify it: deployed at `[[N sites]]` since `[[date]]`, `[[N]]` readings logged.
- Existing customers / pilots: `[[e.g. municipal bodies, tech parks, developers, highway concessionaires]]`
- PotHoleRaja: `[[potholes repaired, m² patched, cities served, average response time, re-failure rate]]`
- Awards, certifications or test reports (material lab tests, IRC compliance): `[[ ]]`
- IP: `[[patents / design registrations filed]]`

---

### 7. Proposed pilot (Government First work order, up to ₹25 lakh)

**Scope:** `[[2–3]]` GBA wards / `[[~10 km]]` of arterial and sub-arterial roads with known chronic failure, chosen with GBA engineers. **Duration:** 6 months covering at least one rain cycle (ideally pre- and post-monsoon).

| Phase | Months | Activities |
|---|---|---|
| Baseline | 0–1 | Joint survey with GBA; mark hotspots; install `[[30–50]]` sensor nodes; onboard dashboard users |
| Operate | 1–5 | Live monitoring; risk alerts to the ward engineer; PotHoleRaja repairs within SLA; geo-tagged repair log |
| Evaluate | 5–6 | Compare pilot vs control stretch; report and scale-up plan for the city |

**Success KPIs (offer to be measured on):**
- Average pothole response time: `[[from X days to < Y hours]]`
- Repeat failure at repaired spots within 90 days: `[[< Z %]]`
- Advance warnings issued before visible failure: `[[target N]]`
- Waterlogging alerts sent to the control room: `[[target]]`
- Cost per m² vs current practice: `[[target saving %]]`

**Indicative budget (edit with your real costing):**

| Head | ₹ lakh |
|---|---|
| Sensor hardware & installation | `[[ ]]` |
| Connectivity, cloud & dashboard (6 months) | `[[ ]]` |
| Pothole repairs (material + crew) | `[[ ]]` |
| Analytics, reporting & GBA training | `[[ ]]` |
| Project management & contingency | `[[ ]]` |
| **Total** | **≤ 25.0** |

---

### 8. Scalability and sustainability (about 150 words)

- **Scale:** Modular nodes plus a cloud dashboard can roll out to all GBA zones and other Karnataka ULBs (Mysuru, Hubballi-Dharwad, Mangaluru, Belagavi) and to PWD / KRDCL highways.
- **Business model after the pilot:** Annual Monitoring-as-a-Service per km, plus an on-demand repair rate contract with SLA, plus data licensing for planning.
- **Sustainability impact:** Fewer repeat repairs mean less bitumen and aggregate used and lower embodied carbon. Smoother roads reduce idling and emissions (this links to the REAP air-quality theme), and waterlogging alerts strengthen climate resilience.
- **Integration:** Open API / CSV export into GBA's existing grievance and GIS systems.

---

### 9. Why us

- Founder background: `[[infrastructure, sustainability, independent director roles: say what is relevant]]`
- Already operating in **both** sensing and repair, so a single accountable vendor for the outcome
- Karnataka-based team that can respond quickly on the ground in Bengaluru

---

### 10. Document checklist (typical; confirm on the portal)

- [ ] Certificate of incorporation
- [ ] DPIIT recognition certificate
- [ ] PAN / GST of the entity
- [ ] Pitch deck (10–12 slides, PDF)
- [ ] Product demo video (2–3 minutes; show the live dashboard and a repair)
- [ ] Evidence of TRL 7+: pilot or customer letters, photos, test reports
- [ ] Founder IDs and profiles
- [ ] Financials / CA-certified turnover (if asked)
- [ ] Partnership / MoU letter between GridMats and PotHoleRaja (if applying jointly)
- [ ] Self-declaration of independence (not a subsidiary)

---

### 11. Next steps (deadline 22 Dec, 5 pm)

1. **Today:** Log in to the portal, download the official guidelines PDF and the list of 23 problem statements, and pick the statement (Section 1).
2. **By 15 Dec:** Fill in the `[[ ]]` figures, finalise the budget, and get partner or customer letters.
3. **By 18 Dec:** Pitch deck and 2-minute demo video.
4. **By 20 Dec:** Submit, so there are two days of buffer before portals slow down at the deadline.
5. Prepare a 5-minute jury pitch for about 12 Jan 2027.
