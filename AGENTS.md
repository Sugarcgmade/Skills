# Skills Workspace Rules

## Structure

- Store each skill in its own directory at the repository root: `<skill-name>/`.
- Keep each skill's files inside its own directory. The entry file is `SKILL.md`.
- Keep Python bytecode and OS artifacts out of version control (enforced by `.gitignore`).
- This file defines conventions for the `Skills` workspace; it is not itself a skill.

## Editing and publishing

- Follow any instructions included with the individual skill.
- Make requested changes inside that skill's directory, and keep `README.md` aligned when adding or removing skills.
- Never commit personal information, private course materials, or credentials.
- Do not publish changes to GitHub unless the user explicitly asks.

## Source

- `research-depth`: adapted from `vtrivedy/skills` (`skills/research-depth`, branch `main`), stored as plain files without upstream Git metadata.
- `courseware-pptx-studio`: locally authored reusable courseware specification, generation, and dual-engine QA skill.
- `feishu-workflow`: lightweight unified router skill wrapping upstream `larksuite/cli` (`@larksuite/cli`) embedded agent skills on demand without vendoring binaries or local credentials.
