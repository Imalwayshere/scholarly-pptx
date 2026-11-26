# GenOffice upstream pin

- Repository: https://github.com/genspark-ai/genoffice
- Commit: `5073e4d36b31100d549163f66c5939ceb00b3638`
- Imported package: `packages/pptx-engine`
- Imported support file: root `LICENSE` and `NOTICE`
- Excluded: `ee/` and all Electron applications

Local integration code imports the pinned TypeScript source directly. Re-pinning requires running the experiment tests, PPTX round-trip checks, full-slide renders, and Microsoft PowerPoint acceptance again.
