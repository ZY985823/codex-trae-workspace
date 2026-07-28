# Backlog

Codex maintains this file. Keep active work at the top. A task may move to `done` only after its merged PR is verified.

## Status Values

`ready` | `in-progress` | `in-review` | `blocked` | `done`

## Active Tasks

| ID | Status | Owner | Branch | Summary | Dependencies |
| --- | --- | --- | --- | --- | --- |
| TASK-001 | done | Codex | `main` | Connect this repository to GitHub and adopt the collaboration files. | none |
| TASK-002 | done | TRAE | `trae/agent-9Skjum` | Connect TRAE Work to the repository and complete a baseline review. | none |
| TASK-003 | ready | Codex | `docs/task-003-review-template-cleanup` | Repair the incomplete review-record Markdown template identified by TRAE. | none |

## Task Template

### TASK-XXX: Short title

- Status: `ready`
- Owner: `Codex` or `TRAE`
- Branch: `feat/task-xxx-short-title`
- Depends on: `none`
- Scope: Describe the smallest independently reviewable result.
- Non-goals: State what this task must not change.
- Contract impact: `none` or link to the affected contract.
- Acceptance:
  - [ ] Observable behavior or deliverable is defined.
  - [ ] Automated tests or an explicit verification command is included.
  - [ ] Required documentation is updated.
  - [ ] PR receives TRAE review.

## Current Follow-up

### TASK-003

- Close the unclosed code fence in `reviews/README.md` and add a concise `## Decision` example.
- Keep the change documentation-only and request TRAE review through a PR before merging.
