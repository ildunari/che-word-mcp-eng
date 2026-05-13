# che-word-mcp-eng — Claude Project Instructions

Project-scoped guidance. Inherits from `~/.claude/CLAUDE.md` and `~/LocalDev/CLAUDE.md`.

## Active profile

**iOS / macOS / Swift dev**. See [.claude/.active-profile](.active-profile).

## What this repo is

SwiftPM-based MCP server / library work. Top-level `Package.swift` defines targets.

Authoritative project guidance lives in the root [CLAUDE.md](../CLAUDE.md) — read it first; this file only adds Claude-tooling defaults.

Cross-agent operational notes live in [AGENTS.md](../AGENTS.md).

## Build / test commands

```bash
swift build
swift test
swift run
```

## Working defaults

- Worktrees go in `~/LocalDev/.worktrees/che-word-mcp-eng/<branch>/` per LocalDev root rules — never inside this repo.
- Prefer the `xcodebuildmcp` / `ios-simulator` MCPs for build/run/UI work over ad-hoc `xcodebuild` shells when available.
- Generated Xcode projects (`*.xcodeproj`) regenerate from `project.yml` via XcodeGen where applicable — don't hand-edit pbxproj.
- Never commit API keys, signing certs, or App Store Connect issuer IDs.
