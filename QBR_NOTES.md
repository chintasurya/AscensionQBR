# Ascension QBR: notes for the next deck

Read this before building the next Ascension QBR. It records the format reference the team shared and the
preferences settled while building the FY27 PI-1 deck (December 2026).

## Reference slide: "Quarterly Accomplishments"

Image: `reference/quarterly-accomplishments-example.png`. Use it as a **format** reference for an
accomplishments slide. Its content belongs to the quarter it was written for, so check every fact against the
new quarter's data before reusing any of it.

**Layout**
- Small eyebrow label: QUARTERLY ACCOMPLISHMENTS
- Large title naming the product area: "Provider Enablement & Business Development"
- **Product Summary** (one or two sentences on what the products do for Ascension)
- Three accomplishments, each with a coloured dot, a heading in the form `Area | Topic`, and a one- or
  two-line description
- A **Key Metrics** panel on the right: one big number, what it measures, and the target with its status
  ("Target: 99% · Target met")

**Content as shown**
- Product summary: PE streamlines credentialing, onboarding and data maintenance across Ascension's provider
  network. BD uses Salesforce HC to recruit providers and manage ongoing relationships.
- **PE | HFN Enhancements:** automatic HFN creation for signed, future-dated agreements; automatic rebuilding
  when key records change; fee schedules visible on each HFN.
- **PE | New Data Structure Release:** deployed a new Salesforce account structure for provider onboarding and
  verified lead management, cascading updates, account validation and credentialing in production.
- **Business Development | Salesforce Enhancements:** hospital-level pipeline reporting and provider specialty
  reporting, standardized imaging task logging, and tracking of why imaging orders go out of network.
- **Key metric:** 99% Healthcare Facility Network (HFN) generation success rate. Target 99%, target met.

**Ideas to carry forward**
- A one-line product summary per area before the accomplishments.
- Metrics shown **against a target** with a met / not met status, not just a number.
- Business Development has its own section. The FY27 PI-1 Jira export covered Provider and Network Services
  only, so ask for BD data if that section is needed.

## How the FY27 PI-1 deck was built

- `build_qbr.py` builds the deck on the IG template with IGPPT's `ig_kit` and runs IGPPT's validator. It
  expects the IGPPT repo next to this one (`../IGPPT/igppt`). Rebuild with
  `python build_qbr.py Ascension_QBR_FY27_PI-1.pptx`.
- `igppt-words.txt` holds names and terms for the spell check.
- `assets/` holds the Ascension logo (original and white-reversed, taken from the PI-1 2025 QBR PDF) and the
  reflection photo.

## Preferences settled with the requester

**Look**
- IG template, theme and Trenda fonts only; no new backgrounds, fonts or themes.
- Gradient backgrounds on the title and agenda slides; plain black (Dark Title Only) on every other slide,
  including the reflection.
- Ascension logo on the title slide; Insight Global logo from the template; no Evergreen branding.
- Executive style: **no icons**; key numbers large and highlighted.
- Feature slides: a stage tracker at the top (Discovery, Design, Build, UAT, Go-live), highlights on the left,
  problem / solution / impact summaries on the right. Every highlight uses the same style: bold coloured
  value, then a one-line explanation.

**Numbers**
- Highlight **business outcomes**, not delivery counts (not "23 work items delivered").
- Do not use **0** as a highlight ("0 duplicates" reads as nothing delivered). Frame positively: "100% record
  separation", "1 platform", "Easy to onboard", "Clear ownership".
- Do not quote object or field counts as impact.
- Never invent figures (for example "100% efficiency"). Design-based claims should be confirmed with the team.

**Header and footer (team standard, December 2026)**
- Every content slide: "INSIGHT GLOBAL | MANAGED TALENT SERVICES" top left with the section name under it,
  the Ascension logo top right, the colour IG logo bottom left, and
  "Insight Global × Ascension | FY27 Q1 QBR" with the page number bottom right. Title and closing slides keep
  their own design. `clean_team_deck.py` applies this to an existing deck and sets every font to Trenda IG Text.

**Content**
- The quarter can run past its last month: FY27 PI-1 included the IP sprint into mid-October.
- Count work items from the Jira export **plus** any sprint missing from it (Sprint 5 came from a sprint
  report screenshot). Exclude cancelled items and items created for the next PI. Items left in
  "Acceptance" were completed; the status was not updated.
- Describe status honestly: features in UAT are "built", not "delivered to production".
- Agenda: Reflection, Quarter at a Glance, Objectives and Business Impact, Key Features, Operational
  Efficiency, Delivery Metrics, Looking Ahead.
- Reflection: a quote with a photo of the person on the right, on the black layout, quote in Trenda italic.
  Do not remove watermarks from images.

**Process**
- Share screenshots for approval **before** building and pushing the final deck.
