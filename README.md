# ISS agent skills

Skills for ISS Mining's Hermes agents. Each folder under `skills/` is one skill.

| Skill | What it teaches |
|---|---|
| `skills/iss-brand` | How to brand an ISS Mining document: colours, typefaces, the logo, the Word layout and the house voice. Includes the logo files and the Word builder. |
| `skills/huddle-report` | How to build, check and send the weekly huddle report from the pipeline: project by project, new sites last, with checks that block sending. Needs `iss-brand` installed beside it. |

## Install on a Hermes agent

Ask the agent, or run on its machine:

```bash
hermes skills install CodingLanding/iss-agent-skills/skills/iss-brand
hermes skills install CodingLanding/iss-agent-skills/skills/huddle-report
```

Or by hand: download this repository, then copy the `skills/iss-brand` folder to `~/.hermes/skills/iss-mining/iss-brand/` on the agent's machine. The skill is available from the next new session; `/iss-brand` loads it.

The Word builder needs `python-docx` and `Pillow` (`pip install python-docx Pillow`), LibreOffice for PDFs, and the Inter and JetBrains Mono fonts.

Internal to ISS Mining. Do not share outside the company.
