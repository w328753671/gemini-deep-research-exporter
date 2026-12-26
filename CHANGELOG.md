# Changelog

## [3.0.1] - 2026-12-26

### Changed
- Updated author attribution to `SharpArrow` across userscript metadata and MIT license.
- Added live GreasyFork install badge and mirror links to `README.md`.

## [3.0.0] - 2026-12-25

### Added
- Dual-format export buttons (**Interactive HTML** and **Word `.docx`**) mounted alongside Gemini's native toolbar button, plus fallback floating bar and Tampermonkey menu commands.
- `document-start` triple capture mechanism (`message` capture phase, `Document.prototype.write/writeln`, `URL.createObjectURL`) for Google `SafeContentFrame` (`*.scf.usercontent.goog/bard_web/shim.html`) interactive widgets.
- Slot-anchored virtualization defense (`preloadAndCaptureSlots` + `slotCapturedMap`) to pre-hydrate and lock lazy-loaded/unmounted `[style*="--x-height"]` widgets and images before export.
- Editorial typography and layout for exported HTML: collapsible TOC sidebar, reading progress bar, lightbox image zoom, print stylesheet, synchronized light/dark theme messaging to embedded widgets, and clean responsive tables.
- Automated Node.js regression suite and GitHub Actions CI workflow.

### Fixed
- Eliminated leaked non-report thought accordions (`thought-accordion`), Material icon ligatures (`check_circle`), duplicate report `<h1>` headers, decorative list markers, and duplicate source card grids while preserving deduplicated clickable references.
- Stripped Gemini StyleX class bloat and bloated `fonts.gstatic.com` `@font-face` blocks inside captured widgets (reducing widget payload by ~89% while adding clean CJK fallback fonts).
- Fixed infinite iframe height growth loop by measuring `document.body` content height instead of `documentElement.scrollHeight` and removing positive feedback offsets.
- Fixed Tampermonkey `@grant` `Proxy(window)` `setImmediate` deadlock inside `docx@8.5.0` / `JSZip` via `patchBrokenSetImmediate()`.
- Removed dynamic `eval`/`new Function` loading in favor of standard `@require` (jsDelivr) for full GreasyFork policy compliance.
