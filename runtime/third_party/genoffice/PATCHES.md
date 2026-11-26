# Local compatibility patches

The vendored source remains pinned to commit `5073e4d36b31100d549163f66c5939ceb00b3638` except for these narrowly scoped fixes:

- `pptx-engine/src/index.ts`: `ensureDefaultContentType` now inserts image media defaults after the root `<Types>` opening tag instead of after the XML declaration. The upstream implementation used the first `>` in the file, producing invalid `[Content_Types].xml` when slides containing images were merged.
- `pptx-engine/src/notes.ts`: a newly created notes master receives a distinct copied theme part (`themeN.xml`) instead of relating to the presentation master's existing theme. PowerPoint 16 rejects the shared-theme package even though permissive ZIP/OpenXML readers reopen it.
- `pptx-engine/src/types.ts`, `generate.ts`, and `parse.ts`: `TextRun.lang` preserves and emits the DrawingML `lang` attribute. The experiment uses this to write `zh-CN` / `en-US`, so PowerPoint applies the correct East Asian line-breaking rules without changing visible text.
- `pptx-engine/src/types.ts`, `generate.ts`, and `parse.ts`: paragraph-level `eaLnBrk`, `latinLnBrk`, and `hangingPunct` are preserved and emitted. Generated academic text explicitly allows CJK wrapping, forbids splitting Latin words, and hangs terminal punctuation instead of creating punctuation-only lines.

The regressions are covered by the engine notes test plus this experiment's build, list-marker/language, round-trip, and external OpenXML-package validation tests.
