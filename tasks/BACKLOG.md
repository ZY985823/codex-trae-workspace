# Backlog

Codex maintains this file. Keep active work at the top. A task may move to `done` only after its merged PR is verified.

## Status Values

`ready` | `in-progress` | `in-review` | `blocked` | `done`

## Active Tasks

| ID | Status | Owner | Branch | Summary | Dependencies |
| --- | --- | --- | --- | --- | --- |
| TASK-001 | done | Codex | `main` | Connect this repository to GitHub and adopt the collaboration files. | none |
| TASK-002 | ready | TRAE | `chore/task-002-trae-github-onboarding` | Connect TRAE Work to the repository and complete a baseline review. | TRAE GitHub authorization |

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

## Current External Action

### TASK-002

- In TRAE Work, use Code mode, authorize GitHub, then open `ZY985823/codex-trae-workspace` on branch `main`.
- TRAE should record its baseline review in `reviews/TASK-002-review.md` and open a PR only if it changes repository content.
