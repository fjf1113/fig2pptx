"""Quality inspection, visual diffing, and closed-loop auto-repair."""

from fig2pptx.quality.inspector import QualityReport, inspect_conversion
from fig2pptx.quality.repair import PipelineResult, convert_with_verification
from fig2pptx.quality.visual_diff import VisualDiffReport, compare_rendered_images

__all__ = [
    "PipelineResult",
    "QualityReport",
    "VisualDiffReport",
    "compare_rendered_images",
    "convert_with_verification",
    "inspect_conversion",
]
