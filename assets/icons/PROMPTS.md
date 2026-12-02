# Icon sources (Gemini)

Generated with Google Gemini (free tier), 2026-11-30, in one conversation so the style
stays consistent. Downloaded originals (1024 x 1024 JPG) are in `source/`.
Process them with `.\tools\Build-Icons.ps1`. It writes the transparent PNGs and
`app.ico` to `PCBSpec\ui\icons\`.

| File | Used for | Prompt |
|---|---|---|
| `source/app.jpg` | Window and taskbar icon, main window header | "Create an image: a square 1:1 application icon in Windows 11 Fluent design style, soft 3D, slight isometric view. Subject: a white technical data sheet document with a folded corner, a small green printed circuit board pattern (copper traces and pads) on the page, and a round blue (#2F6F9F) badge with a white check mark at the bottom right of the document. Clean smooth gradients, subtle soft shadow under the object only. The object is centered and occupies only the central 60% of the canvas, with wide empty margins on all sides. Plain solid pure white background (#FFFFFF), no text, no letters, no border, no frame." |
| `source/pcb.jpg` | TD4PCB card | "Great. Now create a new image in exactly the same style, lighting, angle, colors and framing (square 1:1, object centered occupying only the central 60%, wide empty margins, plain solid pure white background, soft shadow under the object only, no text, no border): a rigid green printed circuit board (PCB) shown as a thick flat rectangular board in slight isometric view, with copper traces, gold pads, a few black chips and small components. No document, no badge." |
| `source/flex.jpg` | TD4FPC card | "Perfect. Same style, lighting, colors and framing again (...): a flexible printed circuit (flex PCB), a thin translucent amber/orange polyimide ribbon bent in a smooth S-curve, with fine copper traces running along it, a gold connector with contacts at one end and a small green rigid section with one black chip at the other end." |
| `source/overmold.jpg` | TD4PCB-Overmold card | **Pending.** Gemini returned "something went wrong" twice, probably the free-tier daily image limit. Prompt to use, in the same conversation: "Same style, lighting, colors and framing (...): an overmolded PCB - a small green circuit board with chips fully encapsulated inside a rounded, smooth, semi-transparent dark blue-grey molded plastic housing, components visible through the plastic, three short metal connector pins on one side. Slight isometric view." Until it exists, the card shows a document glyph. |

## Adding or replacing an icon
1. Generate it on a plain white background with wide margins. The object must not touch the edges.
2. Save it as `assets/icons/source/<name>.jpg`. The name has to match the `Icon` entry in
   `Get-ZPCBSpecConfig` (`pcb`, `flex`, `overmold`) or be `app`.
3. Run `.\tools\Build-Icons.ps1`, then `.\tests\Render-Mockups.ps1` to see the result.
