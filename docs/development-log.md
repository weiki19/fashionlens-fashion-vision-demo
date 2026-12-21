# Development log

All dates refer to the project work in December 2026. Each milestone is a
separate commit so the Git history preserves the order of work.

| Milestone | Commit intent | Evidence of completion |
| --- | --- | --- |
| 01 Workspace and scope | Establish the repository boundary and exclude local course materials | Initial public repository with `.gitignore`, scope statement, and no requirement/template files |
| 02 Inference engine | Implement pretrained models, filtering, ROI constraint, visualization, CLI, and tests | `pytest`: 7 passed; first implementation corrected after an initial test exposed category-filter logic |
| 03 Example inputs | Add five licensed fashion photographs and attribution | Image files, per-work license/source table, and visual contact-sheet review |
| 04 Verified results | Run both official models on the final examples | Generated four-panel PNG files and `results/manifest.json` from a real execution |
| 05 Reproducible documentation | Explain installation, use, architecture, limitations, and test workflow | This log, architecture note, and a README that matches the saved results |
| 06 Course deliverables | Produce the Word paper and 8–12 slide defense deck from verified results | Rendered and visually checked DOCX/PPTX stored in `deliverables/` |

## Engineering notes

- The local environment uses Python 3.12 and CPU builds of PyTorch because the
  course requirement is portability; the inference command records the actual
  device and timing instead of assuming a GPU.
- Model weights are never committed. The first run downloads them through the
  official torchvision weight enums.
- CNKI verification is kept under the local, ignored `_private/` directory.
  The public paper cites the verified bibliographic records, but no library
  proxy URL, access token, or downloaded course template enters Git history.
