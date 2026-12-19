from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
import re


SHARED_BUDGET = 353900
CARE_LIMITS = {1: 0, 2: 110000, 3: 165000, 4: 237500, 5: 300000}
FAMILY_COMPENSATION_LIMITS = {1: 0, 2: 69400, 3: 119800, 4: 160000, 5: 198000}
CLAIM_DEADLINE = "31.12.2028"


def care_grade(value):
    match = re.fullmatch(r"(?:pflegegrad\s*)?([1-5])(?:[.,]0+)?", str(value or "").strip(), re.IGNORECASE)
    return int(match.group(1)) if match else None


def parse_euros(value):
    value = value.strip().replace(" ", "")
    if "," in value:
        value = value.replace(".", "").replace(",", ".")
    try:
        amount = Decimal(value or "0")
        if not amount.is_finite() or not 0 <= amount <= 999999:
            raise ValueError
    except (InvalidOperation, ValueError):
        raise ValueError("Bitte gültige, nicht negative Beträge in Euro eingeben.") from None
    return int((amount * 100).quantize(Decimal(1), rounding=ROUND_HALF_UP))


def estimate(grade, other_care, regular_costs, family_compensation, family_expenses):
    """Amounts are calendar-year totals in integer cents, before reimbursement."""
    available = min(CARE_LIMITS[grade], max(0, SHARED_BUDGET - other_care))
    family_eligible = min(family_compensation, FAMILY_COMPENSATION_LIMITS[grade]) + family_expenses
    eligible = min(available, regular_costs + family_eligible)
    return available, eligible, available - eligible


def quarter_months(quarter):
    first_month = (quarter - 1) * 3 + 1
    return range(first_month, first_month + 3)
