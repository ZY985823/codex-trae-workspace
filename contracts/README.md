# Contracts

Contracts define boundaries that tasks may depend on: public APIs, data schemas, events, commands, and cross-module behavior. Use one Markdown file per contract.

## Contract Template

```md
# <Contract Name>

## Purpose

## Owner

## Consumers

## Interface

Provide typed signatures, JSON Schema, or precise request/response examples.

## Compatibility

State versioning, migration, and deprecation behavior.

## Verification

List contract tests or validation commands.
```

Contract changes must be reviewed before dependent implementation work is merged.
