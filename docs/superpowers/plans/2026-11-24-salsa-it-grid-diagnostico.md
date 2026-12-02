# Salsa IT Diagnostic Grid Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Arrange the six diagnostic cards into two explicit rows of three equal columns.

**Architecture:** Keep the existing cards and behavior. Change only their DOM order and grid definition, using one responsive grid.

**Tech Stack:** HTML, inline CSS, Python unittest HTML parser.

**Spec:** `docs/superpowers/specs/2026-11-24-salsa-it-grid-diagnostico-design.md`

## Global Constraints

- Preserve every card ID, event handler, and HR lookup behavior.
- Wide layout uses exactly three equal columns.
- Narrow layout stacks without horizontal overflow.
- Update template cache version only if an external asset changes; this task changes template HTML only.
- Publish to Oracle Cloud and rebuild `sap-script-web` after local verification.

## Review Focus

- First-row card order must be user, reference user, requester.
- Second-row card order must be environments, operational status, dependency.
- Search button and HR result must remain inside the user card.
- Responsive layout must not force three columns on narrow screens.
- Existing element IDs must remain unique.

---

### Task 1: Reorder and verify diagnostic cards

**Files:**
- Modify: `sap_script_web_cockpit_v2/web_api/templates/index.html`
- Modify: `sap_script_web_cockpit_v2/tests/test_salsa_agent_routes.py`

**Interfaces:**
- Consumes: existing card element IDs and HR lookup controls.
- Produces: `salsa-modal-diagnostic-grid` with six cards in the approved order.

- [ ] Write a failing DOM-order test asserting the six card IDs and their sequence.
- [ ] Run the focused route test and verify RED.
- [ ] Add stable IDs to the six cards, reorder Environment before Status, and set `grid-template-columns:repeat(auto-fit, minmax(180px, 1fr))` with a modal-width rule that yields three columns.
- [ ] Run route tests and JavaScript smoke; verify GREEN.
- [ ] Run `tests/run_all.py`.
- [ ] Deploy the changed template to `140.238.123.30`, rebuild `sap-script-web`, and verify the served HTML order.
