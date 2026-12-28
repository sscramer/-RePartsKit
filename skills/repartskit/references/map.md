# Image map v1

Use UTF-8 JSON. One map describes a single image. Coordinates use the source pixel grid from the top left. Preserve the exact `image` object returned by the prompt, including the SHA-256 if present.

```json
{
  "kind": "image-text-map",
  "version": 1,
  "image": {"width": 960, "height": 540},
  "part": 1,
  "more": false,
  "regions": [
    [40,30,880,92,"","[shape:roundRect] fill=#123654 line=none radius=15"],
    [62,44,836,64,"年度別の実績","#FFFFFF bold center size=34"],
    [40,395,480,90,"Total\nConfirmed","#15324A",{"lines":[{"size":21,"align":"center"},{"size":14,"align":"left"}],"spans":[[0,5,"#A42715",true]]}]
  ],
  "tables": [{
    "x":[40,440,920], "y":[160,220,280,340],
    "cells":[["Year","Amount"],["2025","1,250"],["2026","1,400"]],
    "header":1, "merge":[], "style":{"border":"#8798AE"}
  }]
}
```

## Regions

Each row has `[x,y,width,height,text,style,optionalDetails]`. Keep the entire box inside the image. A missing source pixel dimension or unsupported preset stops conversion.

- Text styles accept `#RRGGBB`, `bold`, `left`, `center`, `right`, `vertical` and `size=32` in source pixels. Without size, the writer estimates a fit. The equivalent Japanese terms 太字、中央、右寄せ、縦書き work too. Use explicit newline escapes.
- `spans` are sorted, non-overlapping `[start,end,color,bold]` in UTF-16 offsets, end excluded. Do not split a surrogate pair. For mixed PPTX paragraphs, `lines` has one object per line, accepting `align`, `ink`, `bold` and `size` in points. DOCX approximates these paragraph styles.
- Shapes have empty text. Use e.g. `[shape:rect] fill=none line=#047767 width=2 dash=dash` or `[shape:rightArrow] fill=#106DD0 line=none`. A solid box can use `gradient=x fillTo=#286CAA`. Separately position the editable label within it. Frames paint last. The exported `presets` array lists all shapes. Unknown presets require a supported substitute or crop.
- A photo or stylized logo is `[50,70,120,80,"","[visual]"]`. Crops contain source pixels, including any text inside. Use the original PNG with the CLI. Only cropped rectangles are embedded. Ensure they are safe to share.

## Tables

`x` and `y` include both outer boundaries and each interior edge in increasing order. Supply exactly one row per y interval and one cell per x interval. Use empty strings for blanks, especially covered cells. `header` counts top header rows. `merge` contains non-overlapping, zero-based `[row,column,rowSpan,columnSpan]`. A cell can also be `{"text":"0012","fill":"#FBFBFF","ink":"#112244","align":"center","bold":true,"size":14}` with size in points. Keep identifiers as strings.

Give each cell's contents only once. An exact text region fully inside a matching cell is folded into that cell in common cases. Different areas can carry identical text. XLSX and CSV use tables only. CSV protects formula-like fields with a leading apostrophe. JSON numbers lose leading zeros, so quote exact values.

## Continuation

Use the same dimensions and digest across parts. Number from 1. Set `more:true` on all except the final part. Each table must be complete in one part. There is no cross-part deduplication. Use `node scripts/cli.js convert a.json b.json --out page.pptx`.

## Limits

One image per output, up to 40 MP and 32,768 px per side. Up to 128 parts, 2,000 regions, 256 crops, 64 tables and 25,000 cells across a map. A slide or document requires a height-to-width ratio from 0.1 through 5.6. Adjust very tall scans by splitting at page boundaries.
