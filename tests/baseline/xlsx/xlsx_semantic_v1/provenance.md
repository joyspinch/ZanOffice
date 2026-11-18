# xlsx_semantic_v1 provenance

- generator: tools/mkcorpus/mkcorpus.zan (no Office required)
- parts written by hand - independent truth, not via this repo writer
- features: shared formulas (si=0 relative master A1*2 with followers,
  si=1 mixed master $A$1+B1 with followers) on sheet 1; sheet 2 has its
  own si=0 group with a different master (A1+1) - si is worksheet-scoped
  (ECMA-376 18.3.1.40); theme part with a custom clrScheme, theme-colored
  fonts (tint -0.25 / 0.4, dk1, lt1), darkGrid pattern fill, linear
  gradient fill
- expected values (independently derived, see golden.facts):
  accent1 4472C4 + tint -0.25 = #2F5597 (Excel 'Darker 25%')
  accent1 4472C4 + tint  0.40 = #8FAADC (Excel 'Lighter 40%')
  theme index 1 = dk1 #000000 / theme index 0 = lt1 #FFFFFF
  darkGrid fill -> bgColor #FFCC99 (ISO/IEC 29500-1 18.8.20)
  gradient #204060->#6080A0 -> stop mean #406080
  shared follower formulas: A2*2 / A3*2 and $A$1+B2 / $A$1+B3
  sheet 2 follower formula: A2+1 (its own si=0 group)
- unmodeled parts: docProps/core.xml, docProps/app.xml
- gate: tests/gates/xlsx_gate.zan (Office independent)