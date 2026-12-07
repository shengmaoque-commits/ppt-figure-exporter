# PPT Figure Exporter

Export figures from PowerPoint slides for papers, posters, and reports. The Windows desktop app renders a slide at the requested DPI, then exports the region you select. The browser edition provides the same basic cropping workflow for images you already have.

![Windows desktop app with a crop selected on a PowerPoint slide, a 600 DPI setting, and a cropped preview](docs/images/desktop-crop.png)

*Windows desktop edition shown in Simplified Chinese. The blue box shows the export area, and the panel on the right shows the cropped preview and final pixel dimensions.*

## Choose an edition

| | Windows desktop | Browser |
| --- | --- | --- |
| Start here | Download the Windows ZIP from [Releases](../../releases), extract it, and run `PptFigureExporter.exe` | Download and open [`index.html`](index.html) in a browser |
| Input | PowerPoint `.pptx` | PNG, JPEG, WebP, BMP |
| Output | PNG, TIFF, JPEG, BMP | PNG, JPEG, BMP |
| Preview | Updates when you open a file or change slides | Appears after you open an image |
| DPI | Renders at the selected DPI and records it in the output | Preserves the selected region's pixel dimensions and records the selected DPI |
| Requirements | 64-bit Windows and Microsoft PowerPoint desktop | A modern browser, such as Chrome or Edge |

Both editions open in English. Use the language selector in the upper-right corner to switch between **English** and **简体中文**. Switching keeps the loaded slide or image and the current crop. System file dialogs and the browser's native file chooser may follow the operating system or browser language.

## Windows desktop edition

### Requirements

- A 64-bit Windows system and a working installation of Microsoft PowerPoint desktop.
- A PowerPoint file saved as `.pptx`. For a legacy `.ppt` file, open it in PowerPoint and save a `.pptx` copy first.
- The release ZIP is portable. Extract it before running the EXE.

PowerPoint can be installed on any drive or in a custom folder. The app uses the `PowerPoint.Application` interface registered with Windows, so users do not need to supply a path to PowerPoint. For users with WPS, PowerPoint for the web, or macOS, the browser edition can process an image exported by their presentation app.

### Export part of a slide

1. Save the presentation in PowerPoint, then click **Open** (选择 PPTX) in the exporter or drop the file onto its path field. The first slide appears automatically.
2. Change the **Page** (页码) to preview another slide. Use **Refresh** (刷新预览) after saving changes to the file.
3. Drag across the slide to select the figure. Drag a corner or edge handle to resize the selection, or drag inside it to move it. Hold **Shift** while dragging to draw a new box. The arrow keys nudge the selection when the canvas has focus, and **Esc** restores the full slide.
4. Optionally click **Trim edges** (自动去纯色边). Check the crop preview on the right.
5. Set the DPI, output format, and optional white padding in pixels. Click **Export crop** (导出裁剪图片) and choose where to save. For the full slide, use **Export full slide** (导出整页).

The tool reads the saved presentation and leaves the source file untouched. Choose a new name if the output file already exists.

## Browser edition

![Browser edition showing the selection tightened around a diagram on a blue background](docs/images/browser-crop.png)

*Browser edition after auto-trimming a blue border around a sample figure.*

1. Open `index.html` locally or visit a hosted copy of the page. This edition accepts image files. To crop a slide, export it as an image from your presentation app first.
2. Select or drop an image onto the page. The preview appears as soon as the image opens.
3. Drag to select a region. Resize using the corners, move the box by dragging inside it, or hold **Shift** to redraw it. **Reset crop** (恢复整图) resets the box.
4. Optionally click **Trim solid edges** (自动去纯色边). Choose PNG, JPEG, or BMP, set a DPI tag, and click **Download crop** (下载裁剪图片).

The page runs locally in the browser and sends no image data to a server. It works offline as a single HTML file. Start with a sufficiently large slide image if you need a high-resolution result.

## Cropping and resolution

**Solid borders.** Auto-trim samples all four edges of the current selection. When most samples match a background color, it tightens the rectangle around the visible content and leaves a small margin. This works with white, dark, and colored backgrounds. First draw a box that excludes slide titles, footers, or other nearby content. Check the result when the figure has faint lines, shadows, gradients, or texture near its edges.

**Actual pixels and DPI.** The desktop edition uses the slide's physical size and the chosen DPI to request the output pixel dimensions from PowerPoint. It then crops those rendered pixels. For example, a 13⅓ × 7.5-inch widescreen slide produces about **8000 × 4500 pixels at 600 DPI** before cropping. The browser edition records DPI metadata on existing pixels. At the final layout size, effective DPI equals the image width in pixels divided by its placed width in inches. A 3600-pixel-wide figure placed at 6 inches is 600 DPI.

**Output formats.** PNG and TIFF are lossless and suit figures with labels, diagrams, and thin lines. Use TIFF when required by your publisher. JPEG is useful for photos or smaller files, and it uses lossy compression. BMP is a lossless option where compatibility requires it.

**Limits.** The desktop app allows DPI values from 72 to 2400, subject to an 80-million-pixel limit for the full slide render. Large slide dimensions can exceed that limit even with a small crop. Lowering the requested DPI reduces memory use. The browser edition accepts images of up to 80 million pixels, and individual browsers may have lower canvas limits. Existing photos and screenshots retain the detail available in their original pixels.

## Build and test the Windows app

Run from the repository root in PowerShell. The build script uses the Windows x64 .NET Framework C# compiler and produces `PptFigureExporter.exe` in the repository root. The HTML edition needs no build step.

```powershell
.\build.ps1
```

To run the built-in tests, use a fresh output directory. These tests cover crop coordinates, solid background detection, file formats, pixel dimensions, and DPI metadata. They do not require PowerPoint.

```powershell
$testDir = Join-Path $env:TEMP ("ppt-export-tests-" + [guid]::NewGuid().ToString("N"))
$arguments = @('--self-test', ('"' + $testDir + '"'))
$run = Start-Process -FilePath '.\PptFigureExporter.exe' -ArgumentList $arguments -Wait -PassThru
if ($run.ExitCode -ne 0) {
    Get-Content (Join-Path $testDir 'test-error.txt')
    throw "Self-test failed with exit code $($run.ExitCode)."
}
Get-Content (Join-Path $testDir 'self-test.txt')
```

### Command-line export

The Windows EXE can also be used from a PowerShell script. The example below exports slide 3 at 600 DPI. The optional crop is `left,top,width,height`, as fractions of the slide, measured from the upper-left corner. Omit it to export the entire slide. Supply a filename ending in `.png`, `.tif`, `.tiff`, `.jpg`, `.jpeg`, or `.bmp` in an existing directory.

```powershell
$arguments = @('--render', '"slides.pptx"', '3', '600', '"figure.png"', '0.1,0.2,0.6,0.5')
$run = Start-Process -FilePath '.\PptFigureExporter.exe' -ArgumentList $arguments -Wait -PassThru
if ($run.ExitCode -ne 0) {
    Get-Content '.\figure.png.error.txt'
    throw "Export failed with exit code $($run.ExitCode)."
}
```

## Troubleshooting

| Symptom | What to check |
| --- | --- |
| The EXE cannot open PowerPoint | Try opening Microsoft PowerPoint desktop manually. If it shows a setup, licensing, or file dialog, resolve it in PowerPoint and try again. |
| The preview shows an older revision | Save the file in PowerPoint and click **Refresh**. |
| Auto-trim leaves extra space or crops a faint mark | Resize the crop manually. Keep unwanted objects outside the selection, and check the preview before saving. |
| High DPI export exceeds the size limit | Lower the DPI. The app renders the full slide before cropping. |
| The HTML page cannot open a PPTX | Export the slide as an image first, or use the Windows desktop edition. |

## Publish on GitHub

- Commit `src/`, `docs/images/`, `build.ps1`, `index.html`, `README.md`, `LICENSE`, and `.gitignore` to the repository.
- Attach `PptFigureExporter-win-x64.zip` as a GitHub Release asset. The ZIP contains the Windows EXE, the standalone HTML edition, this README, and the license.
- To host the browser edition, configure GitHub Pages to publish from the repository root containing `index.html`.

## License

Released under the [MIT License](LICENSE). Include the license when redistributing the software.
