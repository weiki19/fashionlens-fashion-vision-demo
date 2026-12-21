# Development log

All dates refer to the project work in December 2026. Each milestone is a
separate commit so the Git history preserves the order of work.

| Milestone | Commit intent | Evidence of completion |
| --- | --- | --- |
| 01 Workspace and scope | Establish the repository boundary and exclude local course materials | Initial public repository with `.gitignore`, scope statement, and no requirement/template files |
| 02 Inference engine | Implement pretrained models, filtering, ROI constraint, visualization, CLI, and tests | Initial suite exposed an overly broad category filter; corrected and extended during real-run review |
| 03 Example inputs | Add five licensed fashion photographs and attribution | Image files, per-work license/source table, and visual contact-sheet review |
| 04 Verified results | Run both official models on the final examples | Official transforms and nested-box suppression were added after real-run inspection; current verification: 11 fast tests and the optional real-model smoke test passed; five PNG panels and `manifest.json` generated |
| 05 Reproducible documentation | Explain installation, use, architecture, limitations, and test workflow | This log, architecture note, and a README that matches the saved results |
| 06 Course deliverables | Produce the Word paper and 8–12 slide defense deck from verified results | Rendered and visually checked DOCX/PPTX stored in `deliverables/` |

## Corrections made visible by verification

1. The first filter test showed that the complete model category table had
   been treated as the allow-list. The code now accepts only the six declared
   fashion-related labels.
2. The first real inference looked implausible. Inspection showed raw 0–255
   detector input and no ImageNet normalization for DeepLabV3. The pipeline
   now applies each official weight enum's own transforms and resizes logits
   back to the input dimensions. Commit `d134710`.
3. Visual review found a low-IoU nested upper-body box inside a full-body
   person box. Same-class candidates whose area is at least 85% contained in a
   higher-scoring accepted box are suppressed; different classes remain
   independent. Commit `b2de053`.

## Engineering notes

- The local environment uses Python 3.12 and CPU builds of PyTorch because the
  course requirement is portability; the inference command records the actual
  device and timing instead of assuming a GPU.
- Model weights are never committed. The first run downloads them through the
  official torchvision weight enums.
- CNKI verification is kept under the local, ignored `_private/` directory.
  The public paper cites the verified bibliographic records, but no library
  proxy URL, access token, or downloaded course template enters Git history.
