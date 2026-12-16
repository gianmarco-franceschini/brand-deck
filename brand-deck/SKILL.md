---
name: brand-deck
compatibility: Creating the file requires code execution and Python 3 with python-pptx and Pillow. Converting to .key requires a Mac with Keynote.
description: Use when someone provides brand materials (logo, brand book, guidelines, graphics, website screenshots) and wants a presentation, slide deck or pitch in that brand's colors and style, in PowerPoint, Keynote or Canva. Triggers include "presentation with our brand colors", "on-brand slides", "deck with our logo", "brand deck".
---

# brand-deck

From a brand's materials to a consistent presentation. The principle: **use only what the brand states or shows; ask for whatever is missing.**

Reply in the user's language. Slides are written in the language requested for the presentation.

## Steps

### 1. Read the materials
Open everything the user provides. Order of reliability when sources disagree:

1. brand manual or guidelines (written color codes and fonts);
2. vector files (in an SVG the color codes are in the file text);
3. colors extracted from images: `python3 scripts/extract_colors.py logo.png artwork.jpg`;
4. colors judged by eye: only if you cannot run code, and label them "approximate".

Point out every contradiction between sources.

### Adapt the presentation to the brand's graphics
If the brand provides graphics (posts, flyers, website, illustrations), **look at them one by one**: the presentation should look like part of the same family. If you cannot see images, ask for a description. Note:

| What you observe | Where it goes in `brand.json` |
|---|---|
| Recurring shape: circles / sharp corners / rounded corners / diamonds and diagonals | `motif`: `circle` / `square` / `rounded` / `diamond` |
| Composition: many shapes / boxed / lots of white and order / flat fills | `graphics`: `designer` / `rich` / `professional` / `simple` (posts that all share one layout: `social`) |
| Illustrations, photos or backgrounds without text, meant as decoration | `art`: `{"cover": "...", "section": "...", "closing": "..."}` |
| Signature, numbering, recurring initials | `signature`, `page_numbers`, `badge` |

`art` takes only brand files without writing: a finished post with its own text would clash with the title. The script crops the edges to fill the right half, without stretching or recoloring. If an explicit style request (for example "more professional") conflicts with the graphics, the request wins. In the brand sheet to be confirmed, say what you recognized and in which file.

### 2. Get the brand sheet confirmed
Show this sheet and **wait for confirmation** before creating slides. For each item say where it comes from; write "missing" if there is none.

| Item | Content |
|---|---|
| Colors | primary, secondary, accent, background, text (hex codes) |
| Fonts | headings, body, fallback if unavailable |
| Logo | main file, version for dark backgrounds |
| Style | tone, recurring shape, composition, usable graphics (and from which file) |

Save the confirmed sheet as `brand.json` and give it to the user: next time they reuse it and this step becomes a quick check.

### 3. Ask for the content
Whatever the user has not said yet: topic, audience, goal, number of slides, **logo or not** (`none`, `cover`, `all`), **which program they want to use (PowerPoint, Keynote or Canva)**: always ask if they have not said. Propose an outline. Do not invent data, figures, clients or quotes: where they are missing, leave `[to be completed]`.

**Native elements only.** Build text, shapes, boxes and decorations with the objects of the chosen program, so they stay editable. Do not create a slide or decoration as a flat image; the only images are the photos and logo the user provides.

### 4. Create the file
With code execution (requires `python-pptx` and `Pillow`):

```bash
python3 scripts/make_deck.py brand.json deck.json presentation.pptx
```

The script puts the colors in the file theme, keeps the logo proportions and prints **warnings** (contrast, long texts, hard-to-read logo). Fix what you can and report the rest to the user. If you can see the rendered slides, check them one by one.

Without code execution: deliver the outline slide by slide with title, texts, background and text colors, and logo position. State clearly that the file was not created.

### Keynote, for Mac users
The `.pptx` opens directly in Keynote. If the user wants a `.key` file and you can run commands on their Mac:

```bash
osascript scripts/to_keynote.applescript presentation.pptx presentation.key
```

macOS may ask for permission to control Keynote, and Keynote may show a notice to dismiss: if the command times out, ask the user to look at the Keynote window. Otherwise two clicks are enough: open the `.pptx` with Keynote and save. Check fonts and positions. Say the `.key` is ready only if the file exists.

### 5. Canva, if requested

**With a connection (Canva connector or plugin): build the presentation directly in Canva, with the exact color codes.** Ask before creating a design in the user's account; do not edit originals.

1. Get a 1920×1080 working design with as many pages as slides: a new one, or a **copy** of one of the user's presentations. Automatic generation from text can fail for lack of AI credits and redesigns in its own way.
2. Open an editing session on the copy. On each page remove all elements, set the background with the color code, add texts and shapes (same positions as the `.pptx`: 144 px per inch, points × 2 for text size), and look for the brand font. Add signature and numbering if used, and the logo if it is already among the uploads.
3. Check the thumbnails of **all** pages, then save. Rename the design with a clear title.

**Without a connection:** the user drags the `.pptx` onto the Canva home page and rechecks fonts and positions. Charts, tables, SmartArt, WordArt or gradients added by hand may not import correctly. Some connectors reject PPTX (`Unsupported file format`): use the same manual route.

Do not upload brand materials or the file to public sites to obtain a link. Say the presentation is in Canva only after you have received the design link.

## File format

`brand.json` (paths are relative to the file; `primary`, `background`, `text` are required):

```json
{
  "name": "Brand name",
  "colors": {"primary": "#0B3D2E", "secondary": "#E8E0CF", "accent": "#D9643A",
             "background": "#FFFFFF", "text": "#1A1A1A"},
  "fonts": {"heading": "Georgia", "body": "Arial"},
  "logo": {"file": "logo.png", "on_dark": "logo-white.png"},
  "logo_placement": "all",
  "signature": "Brand name / claim",
  "page_numbers": true
}
```

`graphics`: `"simple"` (default) or `"rich"`, which adds concentric circles and dot grids to opening slides and numbered boxes to lists; `badge` (for example `"AI"`) is the text inside the circle. `"designer"` is the most elaborate level: a different composition per slide type (split cover with a large circle and badge; section on an accent background with a giant number; side-by-side cards for up to 3 points, a step path for 4; closing with contacts in boxes, separated by `·` in `subtitle`). Think like a graphic designer: one dominant element per slide, strong size differences, a grid with constant margins, shapes that bleed off the edge, never the same layout twice in a row. Suggest `designer` when the user asks for more elaborate graphics and always check the preview. `"professional"` is the restrained style, for formal contexts or when the user asks for something more professional or minimal: light pages, section and closing on the darkest brand color, the same grid on every slide, thin lines, accent color only for small marks. If `signature` is `"Name / Role"`, the name goes in the footer and the role above the cover title (or set `eyebrow` on the slide). In Canva use the same grid: 140 px margin, near-white background, thin circles on the cover, no large shapes. Suggest `rich` if the brand graphics use shapes and boxes, and reuse the same shapes when composing directly in Canva.

`"social"` is for brands whose graphics are posts sharing one layout: label top left (`eyebrow` on the slide, otherwise the role from `signature`), page number, line and signature at the bottom, dot grid on sections, boxes in the primary color, `cta` (default "Get in touch") above the contacts on the closing slide. With `"photo": "photo.jpg"` the cover puts the photo on the right, cropped and not retouched: ask the user for it or use the one in their posts, if they have the right to use it. Without a photo the circles stay.

`motif` changes the shape of the decorations in every style; `art` (PNG or JPG paths) places a brand graphic on the cover, sections or closing instead of the drawn shapes. In Canva use the same shape, and for `art` an image already among the user's uploads.

`signature` (at the bottom of every slide) and `page_numbers` (`01 / 05`) are optional: use them if they appear in the brand graphics.

`deck.json`:

```json
{"slides": [
  {"type": "cover", "title": "Title", "subtitle": "Subtitle"},
  {"type": "section", "title": "New chapter"},
  {"type": "bullets", "title": "Title", "bullets": ["Point one", "Point two"]},
  {"type": "columns", "title": "Title", "columns": [
    {"heading": "Before", "bullets": ["..."]}, {"heading": "After", "bullets": ["..."]}]},
  {"type": "quote", "quote": "Sentence", "author": "Author"},
  {"type": "image", "title": "Title", "image": "photo.jpg", "caption": "Caption"},
  {"type": "closing", "title": "Thank you", "subtitle": "Contacts"}
]}
```

Every slide also accepts `"notes"` for speaker notes.

## Common problems

| Problem | What to do |
|---|---|
| Logo in SVG or PDF | The script needs PNG or JPG: ask for a PNG with a transparent background, or convert it without altering it |
| Dark logo on a dark background | Ask for the light version; meanwhile the script puts it on a light plate |
| Brand font not installed on the user's computer | Fonts are not embedded in the file: say so and suggest a fallback |
| More than 6 points on a slide | Split into two slides |
| Accent color used for small text | Keep it for shapes and details |
