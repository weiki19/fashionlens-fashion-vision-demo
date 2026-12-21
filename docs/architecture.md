# System architecture

FashionLens keeps the two course models independent and joins them only at
the presentation layer.

![FashionLens inference flow](assets/architecture.png)

## Data flow

1. Read an RGB image, optionally downscale it so its longest side does not
   exceed the configured limit, and preserve its original aspect ratio.
2. Run Faster R-CNN with torchvision's official ResNet-50/FPN COCO weights.
3. Keep only sufficiently confident detections from six supported categories:
   person, backpack, umbrella, handbag, tie, and suitcase.
4. Run DeepLabV3 with torchvision's official ResNet-50 weights and decode one
   class index per pixel with `argmax`.
5. Build a boolean region of interest (ROI) from the union of kept detection
   boxes. Outside that region, replace the semantic class with background.
6. Render input, detections, raw semantic prediction, and ROI-constrained
   visualization in a four-panel report. Save one JSON manifest for the batch.

## Design decisions

- **No fine-tuning:** the project tests a reproducible pretrained baseline.
  Downloading weights happens through torchvision on first use.
- **Explicit category filtering:** COCO has many unrelated classes; filtering
  keeps the visual explanation focused on fashion subjects and carried items.
- **Output-only visualization constraint:** both models always run
  independently. The ROI rule suppresses the display of semantic predictions
  outside detected subjects; it does not fuse models, features, or logits, does
  not create new clothing classes, and cannot repair a missed detection.
- **Separation of inference and drawing:** prediction functions return arrays
  and plain records, so unit tests can validate filtering, ROI construction,
  mask constraint, and rendering without downloading weights.

## Important boundary

DeepLabV3's official torchvision weights use a coarse general-purpose label
set. A decoded `person` mask marks the person region, not a separate shirt,
skirt, or trousers region. The paper therefore calls the output “semantic
segmentation” and treats a dedicated fashion-parsing dataset and fine-tuned
model as future work.
