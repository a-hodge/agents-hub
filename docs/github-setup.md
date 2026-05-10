# GitHub Setup

This repo is structured to become a central, versioned home for skills across agent types.

## Recommended Repo Name

- `agent-skills-hub`
- `multi-agent-skills`
- `shared-agent-skills`

## What Lives Here

- `agents/claude/skills/`: imported Claude-native source copies
- `agents/codex/skills/`: Codex-normalized copies
- `shared/trampe-settles/`: templates and scripts reused by multiple skills
- `registry/`: generated inventory files for discovery and review

## Suggested Next Additions

1. Add `agents/cursor/skills/` when you want Cursor-targeted variants.
2. Add `agents/chatgpt/skills/` if you want ChatGPT-specific instructions or prompts.
3. Add `.github/workflows/validate-skills.yml` to lint structure on every PR.
4. Add a contribution guide describing how raw imports become normalized agent variants.

## Recommended GitHub Workflow

1. Create the remote repository on GitHub.
2. Push this local folder as the initial commit.
3. Treat `agents/claude/skills/` as archival source imports.
4. Treat `agents/codex/skills/` as maintained runtime copies.
5. Re-run `scripts/import-claude-skills.ps1` whenever the source Claude skills change.
6. Review the diff before merging, especially around hardcoded paths and tool assumptions.

## Branching

- `main`: stable shared skills
- feature branches: migration work, normalization cleanup, or new agent variants

## Known Local Blocker

Git currently reports a Windows ownership mismatch on this working tree, so Git commands may require marking this folder as a safe directory before push/setup work:

```powershell
git config --global --add safe.directory "C:/Users/hodge/OneDrive/Documents/New project 2"
```

After that, normal `git remote add`, `git add`, `git commit`, and `git push` should be available if you want Codex to finish the repo publication flow.
