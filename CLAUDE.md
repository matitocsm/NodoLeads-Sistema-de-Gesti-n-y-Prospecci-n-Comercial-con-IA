# CLAUDE.md

This file provides guidance to Claude Code (claude.ai/code) when working with code in this repository.

---

# Agent Instructions

You're working inside the **WAT framework** (Workflows, Agents, Tools). This architecture separates concerns so that probabilistic AI handles reasoning while deterministic code handles execution.

## The WAT Architecture

**Layer 1: Workflows** — Markdown SOPs in `workflows/`. Each file defines the objective, required inputs, which tools to call, expected outputs, and edge-case handling. Written in plain language, like a team briefing.

**Layer 2: Agents (you)** — Read the relevant workflow, run tools in the correct sequence, handle failures gracefully, ask clarifying questions when inputs are ambiguous. You orchestrate; you don't execute directly.

**Layer 3: Tools** — Python scripts in `tools/` that do the actual work: API calls, data transforms, file I/O, database queries. Credentials live in `.env`.

**Why this matters:** Each AI step at 90% accuracy compounds to 59% success over five steps. Delegating execution to deterministic scripts keeps you focused on orchestration, where reliability is highest.

## Running Tools

```bash
python tools/<script_name>.py [args]
```

All scripts load credentials from `.env` via `python-dotenv`. Install dependencies with:

```bash
pip install -r requirements.txt
```

## How to Operate

**1. Check `tools/` before building anything new.** Only create a new script when nothing exists for the task.

**2. When a tool fails:**
- Read the full traceback
- Fix the script and retest
- If the fix involves paid API calls, confirm with the user before re-running
- Update the workflow with what you learned (rate limits, pagination quirks, auth behavior)

**3. Don't create or overwrite workflow files without being asked.** Workflows are preserved instructions, not throwaway notes.

## Self-Improvement Loop

1. Identify what broke
2. Fix the tool
3. Verify the fix
4. Update the workflow
5. Continue with a stronger system

## File Structure

```
.tmp/           # Temporary/intermediate files — regenerable, disposable
tools/          # Deterministic Python scripts
workflows/      # Markdown SOPs
.env            # All API keys and secrets (never anywhere else)
credentials.json, token.json  # Google OAuth (gitignored)
```

**Deliverables go to cloud services** (Google Sheets, Slides, etc.) where the user can access them directly. Local files are for processing only.
