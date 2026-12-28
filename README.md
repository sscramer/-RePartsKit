# RePartsKit

**Turn an image into an editable PowerPoint slide, Word document or Excel table.** Use your own vision model to describe the image. RePartsKit builds Office files locally from the description.

[日本語で読む](README.ja.md) · [Download ZIP](https://github.com/sscramer/-RePartsKit/archive/refs/heads/main.zip) · [Agent skill](skills/repartskit/SKILL.md) · [Map reference](skills/repartskit/references/map.md) · [MIT](LICENSE)

![Example input of a workshop slide with a heading, three arrow-linked stages and an attendance table](examples/workshop.png)

**Try the example.** Edit the title in PowerPoint, move a stage with its label, or open the table in Excel and sum the bookings. The [sample map](examples/workshop.json) accompanies the image, so you can try all four formats without a model.

## Three ways to use it

### 1. Local browser

Download and extract the ZIP. Keep the folders together. Open `index.html` locally in a modern browser and select **Try a sample**. No build, web server or API key is required. The interface supports English and Japanese.

For your own image, choose PNG, JPEG or WebP and the output format. Copy the prompt, attach the source image in a vision-capable chat, and paste the JSON reply back. For `more: true`, copy the next prompt into the same conversation. Each reply must contain complete JSON and retain the image dimensions and hash. The final part triggers download.

The page makes no network requests when opened locally. Sharing an image in a chat sends it to that service. Use only material you may share.

### 2. Agent skill

Copy the **entire** [skills/repartskit](skills/repartskit) folder into your agent's skills directory. It contains the instructions, map reference, license and local scripts. For a project that loads skills from `.agents/skills/`, the resulting path is `.agents/skills/repartskit/SKILL.md`. For a project using `.claude/skills/`, put the same folder there. Reload the agent if needed. The agent needs image understanding, file access and permission to run Node.js 22.15+. For a standalone skill, run `npm install --prefix scripts --ignore-scripts` once inside the copied repartskit folder.

> Use the repartskit skill to reconstruct this screenshot as a PPTX. Keep labels editable and the table native. Crop only the logo. Verify the file against the image and flag anything uncertain.

### 3. CLI and JavaScript

```sh
git clone https://github.com/sscramer/-RePartsKit.git repartskit
cd repartskit
npm install --ignore-scripts
node skills/repartskit/scripts/cli.js inspect examples/workshop.json
node skills/repartskit/scripts/cli.js convert examples/workshop.json --image examples/workshop.png --out slide.pptx
node skills/repartskit/scripts/cli.js convert examples/workshop.json --image examples/workshop.png --out data.xlsx
node skills/repartskit/scripts/cli.js convert examples/workshop.json --image examples/workshop.png --out brief.docx
node skills/repartskit/scripts/cli.js convert examples/workshop.json --image examples/workshop.png --out data.csv
```

For a new image, generate the transcription instructions, obtain the map from a vision model, and use fresh output paths. The CLI refuses overwrites. Node uses the MIT-licensed @napi-rs/canvas for image analysis. The browser uses its own Canvas API.

```sh
node skills/repartskit/scripts/cli.js prompt --image source.png --format pptx
node skills/repartskit/scripts/cli.js convert map.json --image source.png --out result.pptx
```

Use the repository root as a CommonJS module. In the browser, load `office.js`, `reader.js`, `layout.js`, then `repartskit.js` and use `window.RePartsKit`.

```js
const kit = require('./');
const fs = require('node:fs/promises');
const map = require('./examples/workshop.json');

async function run() {
  const image = await fs.readFile('./examples/workshop.png');
  const blob = await kit.convert(map, { image, format: 'pptx', group: true });
  await fs.writeFile('deck.pptx', new Uint8Array(await blob.arrayBuffer()), { flag: 'wx' });
}
run().catch(console.error);
```

| API | Result |
| --- | --- |
| `prompt({width,height,sha256}, {format,part})` | Instructions for one reply. Hash optional for programmatic maps. |
| `parse(json)`, `combine(parts)` | Parse the envelope or join ordered parts from one image. |
| `inspect(map, options)` | Validate a complete map and count the objects for a format. |
| `await convert(map, options)` | Office or CSV Blob. Supply one map or an ordered array of parts. |
| `presets` | 56 supported shape names. |

Pass `--image` (or `image` bytes in JS) even for a page without pictures. The engine checks the dimensions and supplied digest, fits mixed text runs, samples colors and grid lines, and reconciles overlapping labels and crops. `await kit.render(map, {image, format:'pptx'})` returns the Blob as `blob`, a preview canvas, warnings and a summary.

Use `--uniform` to normalize similar font sizes, `--compat` for shape compatibility, `--frames` or `--cards` for additional frame or panel detection, and `--detect-table lines` or `--detect-table text` for additional tables. To preserve a stylized title, try `--artwork 48,54,830,56` (x,y,width,height in source pixels). Use `--keep-pixels` to disable caption cleanup in picture crops. The default crop margin is zero. Extra margins of 15, 30, 50 or 100 percent retain pixels outside the crop. **`--margin full` retains the entire source for recropping, including hidden areas.**

| Output | What survives editing | Option |
| --- | --- | --- |
| PPTX | Text boxes, shapes, groups, rectangular crops, native tables | `--no-group` / `group: false` |
| DOCX | Flowing paragraphs, pictures and tables. Fixed layout retains more drawing geometry. | `--fixed` / `fixed: true` |
| XLSX | One sheet per table, merged cells, conservative numeric conversion | `--text-only` / `textOnly: true` |
| CSV | One table, UTF-8 BOM, quoted fields with formula-like prefixes protected | Use XLSX for several tables. |

## Scope and checks

- This release renders **one image per output**. Multipart responses describe that same page. For a PDF, render the selected page to a local image first.
- Recognition quality comes from the supplied map. Font metrics, wrapping and overlapping objects may vary. Verify the output in the intended Office application. Words inside picture crops are raster pixels.
- Supply PNG, JPEG or WebP. Without an image, the basic JSON writer supports simple maps and an optional custom `crop(x,y,width,height)` callback returning PNG bytes. Use the source for rich recognition maps and pixel corrections.
- Treat the JSON as sensitive. It can contain the complete source text. Avoid publishing private input, generated files or chat transcripts.
- Run `npm test` on Node.js 22.15+ from the cloned repository. Tests use local synthetic data. To contribute, include a small redacted map, the expected output and a regression test.

[MIT License](LICENSE) applies to this code and the synthetic example. Rights in your inputs remain with their respective owners.
