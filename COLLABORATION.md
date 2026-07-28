# Codex-TRAE Git Collaboration

## Roles

- Codex is the coordinator. It owns task decomposition, `tasks/BACKLOG.md`, acceptance criteria, integration decisions, and final verification.
- TRAE is an implementer and reviewer. It works in isolated branches or worktrees, opens pull requests, runs the required checks, and records review results.
- Either side may propose a contract change. The coordinator accepts it before implementation begins.

## Operating Rules

1. Every change starts with a task in `tasks/BACKLOG.md` and an explicit acceptance checklist.
2. One task has one owner and one implementation branch. Do not edit another active task's files without recording a dependency.
3. A pull request must link its task, include tests, and update any affected contract.
4. TRAE reviews every PR marked `@trae-review`; Codex resolves review decisions and performs the final merge check.
5. `main` is protected. Changes reach it only through a reviewed PR with required checks passing.

## Branches And PRs

- Branch: `feat/task-<id>-<slug>`, `fix/task-<id>-<slug>`, or `docs/task-<id>-<slug>`.
- Commit: `<type>(task-<id>): <summary>`.
- PR title: `[TASK-<id>] <summary>`.
- Draft PRs are allowed for early review. Mark the PR ready only when the task acceptance checklist is complete.

## Handoff Protocol

1. Codex creates or updates the task and assigns an owner.
2. The owner creates a branch/worktree, implements the task, and opens a PR.
3. The owner requests TRAE review with `@trae-review` in the PR body.
4. TRAE runs the documented checks and records its result in the PR and `reviews/` when a persistent decision is needed.
5. Codex verifies task acceptance, resolves open comments, updates the backlog, and merges.

## Escalation

- Blocked work: change the task status to `blocked` and state the precise missing decision or dependency.
- Contract conflict: pause implementation and add a proposal under `contracts/` for coordinator review.
- Failed checks: keep the PR open, record the failing command and output summary, then repair in the same branch.
