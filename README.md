# ppt-agent

A [gitagent](https://github.com/open-gitagent/gitagent)-format AI agent that generates polished `.pptx` files. Give it a topic, audience, and a rough slide count — it writes a Python script using `python-pptx`, runs it, and hands you the file.

## Run

Via `npx`:

```bash
npx @open-gitagent/gitagent run \
  -r https://github.com/shreyas-lyzr/ppt-agent \
  --message "Build a 10-slide investor deck for an AI agent platform called Lyzr — Series A audience"
```

Via ComputerAgent (TypeScript):

```ts
import { runTask, LocalSubstrate } from "computeragent";

const result = await runTask({
  source: { type: "git", url: "github.com/shreyas-lyzr/ppt-agent" },
  harness: "claude-agent-sdk",
  envs: { ANTHROPIC_API_KEY: process.env.ANTHROPIC_API_KEY! },
  runtime: new LocalSubstrate(),
  message: "10-slide deck on AI agent reliability for VP Eng audience.",
});
```

The agent writes the `.pptx` into its working directory. Pull it via the harness FS API or the SDK's typed helper:

```ts
const bytes = await agent.fetchArtifact("your-deck-name.pptx");
await Bun.write("deck.pptx", bytes!);
```

## What it produces

- **8–15 slides** scaled to the topic (title → agenda → content → closing)
- **16:9 layout** (13.33" × 7.5") — opens cleanly in PowerPoint, Keynote, Google Slides
- **One consistent palette** + one font (Calibri or Helvetica)
- **Real content**, not placeholders. No "Lorem ipsum", no "Your text here".
- **Bullet points** with hard limits: ≤6 per slide, ≤12 words each
- **Optional stat callouts** — one big number per slide where it makes sense

## What it won't do

- Embed images from URLs / licensed sources — uses shapes + color blocks only
- Animations or transitions
- Speaker notes (unless you ask)
- Convert from existing `.pptx` templates

## Requirements

- `python3` and `pip` available in the runtime environment
- `python-pptx` (the agent installs it on first run)

## Built with

[gitagent](https://github.com/open-gitagent/gitagent) — a git-native, framework-agnostic open standard for AI agents.

## License

MIT
