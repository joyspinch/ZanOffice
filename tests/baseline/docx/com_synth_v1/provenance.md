# com_synth_v1 provenance

- generator: tools/mkcorpus/mkcorpus.zan (no Office required)
- parts written by hand - independent truth, not via this repo writer
- features: plain paragraph, comment anchor + comments part, inline
  drawing + media part, 2x2 table, header reference, footer reference
- unmodeled parts: word/media/image1.png, word/header1.xml,
  word/footer1.xml, word/comments.xml, word/theme/theme1.xml,
  word/settings.xml, word/fontTable.xml, docProps/core.xml,
  docProps/app.xml
- gate: tests/gates/docx_gate.zan (Office independent)
- regenerate: build/mkcorpus.exe docx tests/baseline/docx/com_synth_v1/src.docx
