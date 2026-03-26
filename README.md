# Claude Skills

Curated, researched, and tailored Claude Code skills for global use across all projects.

## Structure

```
skills/
├── gtm/           # Go-to-market: outreach, pipeline, lead ops
├── operations/    # Agency ops: proposals, scoping, client management
├── content/       # Document generation, copywriting, formatting
├── development/   # Code generation, debugging, architecture
└── research/      # Market intel, competitive analysis, tool evaluation
```

## How skills get here

Every skill follows a quality-first process:
1. Understand the use case deeply
2. Research web + GitHub for best existing patterns
3. Tailor to our specific workflow and stack
4. Deploy globally to `~/.claude/commands/`
5. Commit to this repo for version control

## Installation

Skills are symlinked from this repo to `~/.claude/commands/` so they're available across all projects. Run:

```bash
./install.sh
```

## Quality standard

Skills are proactively updated when better patterns emerge. Every update has a clear rationale.
