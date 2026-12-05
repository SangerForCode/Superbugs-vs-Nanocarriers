# Superbugs vs Nanocarriers: Can Nanomedicine Help Win the War on Antimicrobial Resistance?

A critical review that reads two recent papers side by side: one on the WHO's priority list of antibiotic-resistant bacteria and the global response to antimicrobial resistance (AMR), the other on nano-based drug delivery. The report then asks what each tells us about the other.

**This is a literature review, not original research.** It was written for the Reading Course (BITS F382), BITS Pilani, K K Birla Goa Campus, by Ayush Sanger (M.Sc. Chemistry and B.E. Mathematics & Computing). The repository contains the LaTeX source only.

## The two papers

| | Paper | Topic |
|---|---|---|
| 1 | Krishnaprasad, Nayak & Kumar, *J. Antimicrob. Chemother.* (2025), DOI 10.1093/jac/dkaf167 | The WHO Bacterial Priority Pathogens List, 2017 and 2024 |
| 2 | John, *RSC Pharmaceutics* (2026), 3, 43-59, DOI 10.1039/d5pm00179j | Advances in nano-based drug delivery systems |

## What the report covers

- **AMR and the antibiotic pipeline.** The scale of the problem, three eras of antibiotic discovery (golden era, innovation gap, partial return) and the Gram-negative gap.
- **BPPL 2017 vs 2024.** 12 pathogens (3 critical, 6 high, 3 medium) became 15 families and 24 pathogen-drug combinations (4 critical, 7 high, 4 medium). The report examines what changed, progress since 2017, and four challenges that are economic or institutional rather than scientific.
- **Nanocarriers.** Lipid-based, polymeric and inorganic platforms, controlled and stimuli-responsive release, passive and active targeting, and the barriers to clinical translation (toxicity, scale-up, biological barriers).
- **An assessment of each paper**, with strengths, limitations and the reviewer's own view.
- **A synthesis chapter** that maps the two papers onto each other in a table of ten themes, and draws out three points neither paper makes alone:
  1. **The shared obstacle is manufacturing, not science.** Both papers identify batch-to-batch consistency as where nanomedicine stalls.
  2. **Expectations need calibrating.** Paper 1 lists nanotechnology as one of nine strategies with equal weight, but Paper 2 shows that only liposomes have multiple approved products and the antibacterial applications are early-stage.
  3. **Diagnostics may come first.** Nanobiosensors do not need to be administered to patients, so they avoid the toxicity and regulatory problems that dominate nanotherapeutics.

  It also notes a gap: a nanoformulation that restores an old antibiotic would face the same commercial disincentives that Paper 1 calls the "final nail in the coffin".

## Contents

| Path | What it is |
|---|---|
| [`RC_EndSem_Report.tex`](RC_EndSem_Report.tex) and [`sections/`](sections) | The end-semester report: an introduction, three parts (Paper 1, Paper 2, Synthesis), a conclusion and an AI-use declaration |
| [`RC_Handout.tex`](RC_Handout.tex) | A two-page handout covering both papers |
| [`WHO_BPPL_AMR_Report.tex`](WHO_BPPL_AMR_Report.tex) | A four-page standalone summary of Paper 1 |
| [`Nano_Drug_Delivery_Report.tex`](Nano_Drug_Delivery_Report.tex) | A four-page standalone summary of Paper 2 |
| [`build_endsem_slides.py`](build_endsem_slides.py) | `python-pptx` code that built the presentation deck (reference only, see below) |
| [`figures/`](figures) | Institute logos and the Paper 2 figures (CC BY 4.0, credited in the report) |

## Building the documents

```
pdflatex -interaction=nonstopmode RC_EndSem_Report.tex
pdflatex -interaction=nonstopmode RC_EndSem_Report.tex
```

The same command works for the other `.tex` files. `RC_Handout.tex` and `Nano_Drug_Delivery_Report.tex` build completely. `RC_EndSem_Report.tex` and `WHO_BPPL_AMR_Report.tex` use two figures from Paper 1 (`paper5_fig1_antibacterials.png`, `paper5_fig2_approaches.png`). Those are **not distributed**, because Paper 1 is "all rights reserved", so LaTeX reports a missing-file error for each and leaves a blank box. Add your own crops to `figures/` for the full layout.

The slide-deck builder needs `python-pptx`, Pillow and the omitted Paper 1 images, so it will not run on this repository as it stands.

## Notes

- Paper 2 is published under CC BY 4.0, so its figures are included with credit. Paper 1 and the source PDFs are not included.
- Student ID numbers were replaced with `[withheld]`.
- The report includes a declaration that generative AI tools were used as a supporting aid for LaTeX formatting, preparing the reproduced figures and language editing, and that the reading, interpretation, assessments and the comparison between the papers are the author's own.
- No licence has been set for this repository yet.
