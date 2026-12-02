# Salsa IT HR Lookup Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Add a search icon beside the Salsa IT modal user field so a PERNR lookup fetches HR data and persists it with the Jira ticket analysis.

**Architecture:** Reuse the existing asynchronous `hr_lookup` job and read-only PRD RFC service. Add one ticket-scoped persistence operation that stores the validated HR result inside `extracted_data_json`; the modal polls the existing job, persists its result, and renders a compact HR summary.

**Tech Stack:** FastAPI, Pydantic, SQLite JSON fields, vanilla JavaScript, pytest.

**Spec:** `docs/superpowers/specs/2026-11-24-salsa-it-consulta-rh-design.md`

## Global Constraints

- HR reads remain PRD-only and read-only through existing `hr_lookup`.
- No SAP creation or update occurs.
- No Jira write occurs.
- No new dependency or SQLite schema change.
- Frontend changes require an `index.html` cache-busting increment and `docker restart sap-script-web` before runtime validation.

## Review Focus

- Empty or non-numeric PERNR: reject before starting a job and retain existing analysis.
- PERNR longer than eight digits: show validation error and perform no lookup.
- HR collaborator not found: show the backend message and persist nothing.
- Worker timeout or failed job: restore the search button and preserve prior saved data.
- Reopening the modal: render the persisted PERNR, name, email, and suggested SAP username.

---

### Task 1: Ticket-scoped HR persistence

**Files:**
- Modify: `sap_script_web_cockpit_v2/web_api/store.py`
- Modify: `sap_script_web_cockpit_v2/web_api/main.py`
- Test: `sap_script_web_cockpit_v2/tests/test_salsa_it_phase1.py`

**Interfaces:**
- Consumes: existing `hr_lookup` result with `pernr`, `username`, `first_name`, `last_name`, and `email`.
- Produces: `update_salsa_ticket_hr_data(ticket_key: str, hr_data: dict[str, str]) -> Optional[dict[str, Any]]` and `PATCH /api/salsa-it-agent/tickets/{ticket_key}/hr-data`.

- [ ] **Step 1: Write failing persistence and route tests**

Add tests proving that valid HR data is stored in `extracted_data_json`, returned by the route, and survives a fresh read. Assert these keys: `hr_pernr`, `sap_user_id`, `hr_first_name`, `hr_last_name`, and `hr_email`. Add rejection tests for invalid PERNR and missing ticket.

- [ ] **Step 2: Run tests and verify RED**

Run: `.\.venv-rfc\Scripts\python.exe -m pytest sap_script_web_cockpit_v2\tests\test_salsa_it_phase1.py -q`

Expected: FAIL because the store function and route do not exist.

- [ ] **Step 3: Implement minimal store function and route**

Define a Pydantic request containing the five exact HR fields. Validate PERNR as one to eight digits and SAP username with the existing username validator. Store the fields atomically in the existing JSON column, recalculate missing-user state, and return the refreshed analysis.

- [ ] **Step 4: Run tests and verify GREEN**

Run the command from Step 2. Expected: all tests pass.

### Task 2: Search icon, lookup polling, and persisted rendering

**Files:**
- Modify: `sap_script_web_cockpit_v2/web_api/templates/index.html:2335`
- Modify: `sap_script_web_cockpit_v2/web_api/static/js/cockpit.agent.js:16438`
- Modify: `sap_script_web_cockpit_v2/tests/js_smoke.py`
- Test: `sap_script_web_cockpit_v2/tests/test_salsa_agent_routes.py`

**Interfaces:**
- Consumes: existing `POST/GET /api/salsa-it-agent/user/create/hr-lookup` endpoints and Task 1 `PATCH .../hr-data`.
- Produces: `searchSalsaHrData()` and rendering of persisted HR fields in the modal.

- [ ] **Step 1: Write failing frontend contract tests**

Add checks for the search button ID, accessible label, click handler, HR lookup POST, job polling GET, ticket HR persistence PATCH, and persisted HR result element. Assert that invalid input does not call `fetch`.

- [ ] **Step 2: Run tests and verify RED**

Run: `.\.venv-rfc\Scripts\python.exe -m pytest sap_script_web_cockpit_v2\tests\test_salsa_agent_routes.py -q` and `.\.venv-rfc\Scripts\python.exe sap_script_web_cockpit_v2\tests\js_smoke.py`.

Expected: FAIL because the icon and modal lookup function do not exist.

- [ ] **Step 3: Implement the smallest complete modal flow**

Place a keyboard-accessible search button inside the `Utilizador SAP` card beside the input. On click, normalize and validate PERNR, disable the button, start `hr_lookup`, poll with existing timeout constants, persist a successful result through Task 1, rerender the modal, and always restore button state. Render name, email, PERNR, and suggested username below the field. Do not trigger lookup on blur or Enter unless Enter activates the focused search button.

- [ ] **Step 4: Update frontend cache version**

Increment the `cockpit.agent.js` query version in `web_api/templates/index.html`.

- [ ] **Step 5: Run focused tests and verify GREEN**

Run both commands from Step 2. Expected: all checks pass.

### Task 3: Integrated verification and runtime refresh

**Files:**
- Verify: all files changed by Tasks 1 and 2.

**Interfaces:**
- Consumes: completed backend and frontend contracts.
- Produces: verified modal flow ready for live read-only RH testing.

- [ ] **Step 1: Run project safety suite**

Run: `.\.venv-rfc\Scripts\python.exe sap_script_web_cockpit_v2\tests\run_all.py`

Expected: suite passes. Report any pre-existing failure by exact test name.

- [ ] **Step 2: Refresh Graphify**

Run: `graphify update .`

Expected: graph updates without API cost.

- [ ] **Step 3: Restart backend container**

Run: `docker restart sap-script-web`

Expected: container restarts successfully.

- [ ] **Step 4: Verify runtime health**

Confirm the web API becomes healthy and the updated modal asset version is served. Do not execute a real HR lookup unless the user-provided `81000753` is explicitly authorized for live validation.

## Self-review

- Spec coverage: icon placement, PRD read-only lookup, display, persistence, errors, cache busting, and restart are covered.
- Type consistency: frontend and backend use the same five HR field names.
- Proportion: three dependent tasks, no new abstraction or dependency.
