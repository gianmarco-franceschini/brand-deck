# brand-deck

An AI agent skill that turns brand materials (colors, fonts, logo, graphics) into a consistent presentation made of editable text and shapes. Works toward PowerPoint, Keynote and Canva.

## How to use it

**Assistants that read skills.** Copy the `brand-deck` folder into your assistant's skills folder, for example `.claude/skills/` (Claude Code) or `.agents/skills/` (Codex). Then write: "Create a presentation with my brand".

**Chats without skills.** Attach `brand-deck-single-file.md` together with your logo or graphics and write: "Follow this file and create a presentation with my brand". The assistant must be able to run code, otherwise it can only prepare an outline.

The assistant replies in your language.

## By hand

You need Python 3 and the libraries in `requirements.txt`.

```bash
pip install -r requirements.txt
python3 brand-deck/scripts/make_deck.py example/brand.json example/deck.json example.pptx
```

The example uses a made-up brand, "Example Shop".

## What has been tested

| Environment | Status |
|---|---|
| Keynote on Mac | tested |
| Claude (Claude Code) | tested, with the earlier Italian version of the skill |
| Codex, with the folder and with the single file | tested, with the earlier Italian version of the skill |
| Canva, through a connector | tested with Claude, with the earlier Italian version |
| Microsoft PowerPoint | the `.pptx` file is created but **has not been opened in PowerPoint yet** |
| ChatGPT chat, Gemini, Copilot, Cursor | not tested |

## Limits

- Fonts are not embedded in the file: if they are missing on a computer, they are replaced.
- An assistant may ignore the scripts and build the file its own way. Ask it to confirm it ran `make_deck.py`.
- Only use logos, photos and graphics you have the right to use.

## Changing the skill

After a change, rebuild the single file from the repository root:

```bash
python3 tools/build_single_file.py
```

## License

MIT, see `LICENSE`.
