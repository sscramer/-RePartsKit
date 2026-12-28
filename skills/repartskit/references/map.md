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

Each row has `[x,y,width,height,text,style,optionalDetails]`. Keep the entire box inside the image. Use supported shape names or designate complex artwork as a crop.

- Text styles accept `#RRGGBB`, `bold`, `left`, `center`, `right`, `vertical` and `size=32` in source pixels. Without size, the writer estimates a fit. The equivalent Japanese terms 太字、中央、右寄せ、縦書き work too. Use explicit newline escapes.
- `spans` are sorted, non-overlapping `[start,end,color,bold]` in UTF-16 offsets, end excluded. Do not split a surrogate pair. For mixed PPTX paragraphs, `lines` has one object per line, accepting `align`, `ink`, `bold` and `size` in points. DOCX approximates these paragraph styles.
- Shapes have empty text. Use e.g. `[shape:rect] fill=none line=#047767 width=2 dash=dash` or `[shape:rightArrow] fill=#106DD0 line=none`. A solid box can use `gradient=x fillTo=#286CAA`. Separately position the editable label within it. Frames paint last. The exported `presets` array lists all shapes. Unknown presets require a supported substitute or crop.
- A photo or stylized logo is `[50,70,120,80,"","[visual]"]`. Crops contain source pixels, including any text inside. Supply the original PNG, JPEG or WebP. The default crop margin is zero. Larger margins retain pixels outside the visible rectangle. Ensure they are safe to share.

## Source-based typography

Use the original image with the CLI or the browser. A text row can supply emphasis in field 7 and paragraph and phrase styles in field 8. Pixel sizes refer to the source. The occurrence number starts at 1 within the box.

```json
[40,50,620,120,"Notice\nApply today","#112233 fontPx=26",[["today","#D60030",1,true]],{"p":[[36,"center",110,true],[24,"left",100]],"r":[["today",28,1]]}]
```

Each emphasis entry is `[phrase,color,occurrence,bold,optionalHighlight]`. Each paragraph entry is `[fontPx,align,lineSpacingPercent,bold,face]`. Each run is `[phrase,fontPx,occurrence,face]`. Omit trailing properties when uncertain. The engine fits text into the supplied bounds. A region can also be an object with `id`, `bbox`, `observed_text`, `style`, `status` ("legible" or "uncertain"), and optional `confidence`, `emphasis` and `rich`.

## Tables

`x` and `y` include both outer boundaries and each interior edge in increasing order. Supply exactly one row per y interval and one cell per x interval. Use empty strings for blanks, especially covered cells. `header` counts top header rows. `merge` contains non-overlapping, zero-based `[row,column,rowSpan,columnSpan]`. A cell can also be `{"text":"0012","fill":"#FBFBFF","ink":"#112244","align":"center","bold":true,"size":14}` with size in points. Keep identifiers as strings.

Give each cell's contents only once. An exact text region fully inside a matching cell is folded into that cell in common cases. Different areas can carry identical text. XLSX and CSV use tables only. CSV protects formula-like fields with a leading apostrophe. JSON numbers lose leading zeros, so quote exact values.

## Continuation

Use the same dimensions and digest across parts. Number from 1. Set `more:true` on all except the final part. For source-based conversion, split long tables between rows, keeping the same table `id`, column boundaries and adjoining y edges. Set `start` to the number of preceding rows. Keep merged ranges together. Use `node scripts/cli.js convert a.json b.json --image input.png --out page.pptx`.

## Limits

One image per output, up to 40 MP and 32,768 px per side. The source-based path accepts up to 300 regions including table rows, 24 table blocks, 120 rows per table and 40 columns. A slide or document requires a height-to-width ratio from 0.1 through 5.6. Split very tall scans at page boundaries.
