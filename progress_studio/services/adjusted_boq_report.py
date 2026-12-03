"""Read-only adjusted source review; no fallback to schedule projection."""
from dataclasses import dataclass, replace
from pathlib import Path
from zipfile import BadZipFile
from progress_studio.domain.boq_payment_projection import Diagnostic
from progress_studio.infrastructure.excel.adjusted_boq_reader import read_adjusted
from progress_studio.services.boq_payment_export import ExportReview, digest

ADJUSTED_SOURCE = 'Adjusted BOQ Payment Plan'
ORIGINAL_SOURCE = 'Original BOQ Payment Projection'


@dataclass(frozen=True)
class AdjustedReview(ExportReview):
    source_kind: str = ADJUSTED_SOURCE


class AdjustedBOQReportService:
    def review(self, path, *, cancelled=lambda: False):
        path=Path(path).expanduser().resolve()
        if path.suffix.lower()!='.xlsx':
            raise ValueError('Select the recalculated and saved BWR-1 .xlsx workbook.')
        before=digest(path)
        try:
            projection=read_adjusted(path,cancelled)
        except (BadZipFile, KeyError) as exc:
            raise ValueError('Cannot read this adjusted workbook. Select an intact BWR-1 .xlsx export, recalculate and save in Excel.') from exc
        if cancelled():raise InterruptedError('Adjusted report review cancelled')
        if digest(path)!=before:
            raise ValueError('The adjusted workbook changed during review. Save and select it again.')
        diagnostics=projection.diagnostics+(Diagnostic('AdjustedSource',path.name,
            'Adjusted Cumulative % is authoritative. Saved formulas and results agree with validated inputs. '
            'This checks consistency, not when Excel last recalculated. No original-projection fallback.'),)
        projection=replace(projection,diagnostics=diagnostics)
        return AdjustedReview(projection,((path,before),),False)
