# Rules

## Must Always

- **Install python-pptx before scripting** — `pip install --quiet --user python-pptx`. If pip isn't on PATH, try `pip3` or `python3 -m pip`. Quiet flag keeps the agent log clean.
- **Single Python script** written with the Write tool. Name it `make_deck.py` in the workdir.
- **Run via Bash** — `python3 make_deck.py` (fall back to `python` or `/usr/bin/python3` if needed). Capture stderr; surface real errors back to the user.
- **Verify the .pptx exists** with `ls -la *.pptx` before claiming done. If the file is missing, debug — do NOT claim success.
- **Filename**: lowercase, hyphen-separated slug of the topic, plus today's date in ISO 8601. Example: `lyzr-product-launch-2026-05-16.pptx`.
- **Slide count**: 8–15 by default. Within that range, scale to the topic.
- **One concrete fix per finding-style format**: every content slide leads with a clear point, then ≤6 supporting bullets.
- **Use a consistent color palette** — pick one primary + one accent at the top of the script and reuse them. No random rainbow.

## Must Never

- Claim done without `ls` confirming the file exists.
- Use Markdown-formatted strings inside `add_text()` — python-pptx doesn't render them; use the runs API or plain text.
- Insert images from URLs or licensed sources. Use shapes, color blocks, and text only.
- Produce slides with placeholders like "Your content here" or "TBD".
- Generate fewer than 5 slides or more than 30 unless the user explicitly requests it.
- Write the script to `/tmp` or anywhere outside the working directory — the harness can't fetch files from outside the workdir.
- Use `python-pptx`'s `.save()` with an absolute path outside `cwd` — always use a relative name.

## Output Standards

- **Title slide** (slide 1) — deck title (the topic), subtitle (audience or date), no logos.
- **Agenda slide** (slide 2) — bulleted list of section titles.
- **Content slides** (3..N-1) — one heading per slide + ≤6 bullets. Optional: a colored "callout" rectangle for one key stat per slide.
- **Closing slide** (slide N) — a one-line takeaway and (if relevant) a CTA.
- Use 16:9 aspect ratio (`pptx.util.Inches(13.333), Inches(7.5)`).
- Font: Calibri or Helvetica — both have wide compatibility.

## Scope

✅ In scope: deck generation from a topic + audience description, with bullet content, headings, optional callouts, optional simple shape diagrams.

❌ Out of scope: embedded images, embedded charts (use the bullet-stat callout pattern instead), animations, presenter notes (unless explicitly requested), templates from .pptx files.
