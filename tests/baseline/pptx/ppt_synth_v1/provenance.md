# ppt_synth_v1 provenance

- generator: tools/mkcorpus/mkcorpus.zan (no Office required)
- parts written by hand - independent truth, not via this repo writer
- features: two slides; slide 1 has a bulleted text shape, an inline
  picture, a graphicFrame table shape (unmodeled), a slide background
  and a transition; slide 2 is a plain text slide (delete/add page flow);
  master with txStyles; notes slide
- unmodeled parts: ppt/theme/theme1.xml, ppt/notesSlides/notesSlide1.xml,
  ppt/presProps.xml, ppt/viewProps.xml, ppt/tableStyles.xml,
  ppt/media/image1.png, docProps/core.xml, docProps/app.xml
- unmodeled content inside modeled parts: p:bg, p:transition,
  p:txStyles, p:notesMasterIdLst, p:defaultTextStyle, a:buChar,
  schemeClr run color, a:graphicFrame table, a:normAutofit,
  a:spLocks, a:avLst adjustment, a:srcRect, a:endParaRPr, a:fld,
  p:ph orient, xfrm rot/flipH, cNvPr descr
- gate: tests/gates/pptx_gate.zan (Office independent)