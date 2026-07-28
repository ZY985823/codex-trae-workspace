# Backlog

Codex maintains this file. Keep active work at the top. A task may move to `done` only after its merged PR is verified.

## Status Values

`ready` | `in-progress` | `in-review` | `blocked` | `done`

## Active Tasks

| ID | Status | Owner | Branch | Summary | Dependencies |
| --- | --- | --- | --- | --- | --- |
| TASK-001 | blocked | Codex | `docs/task-001-collaboration-bootstrap` | Connect this repository to GitHub and adopt the collaboration files. | GitHub repository URL and access authorization |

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

## Blockers

### TASK-001

- Missing external input: the target GitHub repository URL and authorization for Codex to push the initial branch. TRAE can be connected after the repository is available in its Code mode.
