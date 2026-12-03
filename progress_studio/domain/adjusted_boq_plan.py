"""Adjusted BOQ plan values; no Activity allocation or editable second source."""
from dataclasses import dataclass
from decimal import Decimal
from progress_studio.domain.boq_payment_projection import ItemPeriod, ItemProjection


@dataclass(frozen=True)
class AdjustedPeriod(ItemPeriod):
    state: str = ''


@dataclass(frozen=True)
class AdjustedItem(ItemProjection):
    origin: str = 'Adjusted BOQ plan'


def adjusted_periods(values, periods, amount, mapping_coverage, mapping_status):
    valid_money = amount is not None and amount.is_finite() and amount >= 0
    previous = Decimal(0)
    results = []
    for identity, value in zip(periods, values):
        movement = value - previous if value is not None and previous is not None else None
        money = amount * value if valid_money and value is not None else None
        delta = amount * movement if valid_money and movement is not None else None
        warnings = ('Decreasing Requirement',) if movement is not None and movement < 0 else ()
        results.append(AdjustedPeriod(identity, mapping_coverage, Decimal(0), value, value,
            movement, money, money, delta, 'Complete' if value is not None else 'IncompleteRequirement',
            warnings, (), ('Known cumulative' if value is not None else 'Unknown cumulative')
            + '; Original mapping: ' + mapping_status))
        previous = value
    return tuple(results)
