# Agent Skills Hub

Central repository for reusable skills across multiple coding agents.

## Goals

- Keep original agent-specific skill sources for provenance.
- Generate Codex-friendly skill copies from existing Claude skills.
- Give us one repo layout that can grow to other agent types later.

## Repository Layout

```text
agents/
  claude/
    skills/        # Raw imported Claude skill folders
  codex/
    skills/        # Codex-normalized copies
scripts/
  import-claude-skills.ps1
shared/
  trampe-settles/
    scripts/       # Shared helper scripts used by multiple skills
    templates/     # Shared DOCX templates and other portable assets
registry/
  skills.json      # Generated inventory of imported skills
  skills.md        # Human-readable catalog
docs/
  github-setup.md
```

## Current Workflow

1. Put Claude skill folders in a source directory.
2. Run `scripts/import-claude-skills.ps1`.
3. Commit both the raw Claude source copies and the Codex-normalized copies.

The importer currently does four things:

- Copies skill folders with `SKILL.md` into `agents/claude/skills/`
- Creates Codex copies in `agents/codex/skills/`
- Strips Claude-only frontmatter down to `name` and `description`
- Rewrites the most obvious hardcoded local paths into repo-shared paths
- Generates machine-readable and human-readable registries

## Import Command

```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\import-claude-skills.ps1 `
  -SourceRoot "C:\Users\hodge\OneDrive\_work-portal_\_trampe_settles_\_skills_"
```

## Notes

- `agents/claude/skills/` is the archival source-of-truth copy for imported Claude skills.
- `agents/codex/skills/` is the runtime-friendly copy for Codex.
- Shared templates and scripts that were previously referenced by absolute local paths are centralized under `shared/trampe-settles/`.
- If we later add Cursor, ChatGPT, Gemini, or internal agents, they can follow the same `agents/<agent>/skills/` convention.
- GitHub publication notes live in `docs/github-setup.md`.
