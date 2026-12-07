"""Independent Python reference model for the documented donation rules."""

from __future__ import annotations

import re
from collections import Counter
from dataclasses import dataclass, field
from datetime import date, datetime
from decimal import Decimal, InvalidOperation
from typing import Iterable


DONATION_DESCRIPTION = "Holiday Food Bank Donation"
MAX_AMOUNT = Decimal("9999999999999.99")
_DESCRIPTION_PATTERN = re.compile(
    r"^holiday food bank donation(?:\s*\$(?:[0-9]+(?:\.[0-9]{1,2})?|\.[0-9]{1,2}))?$",
    re.IGNORECASE,
)
_TEXT_AMOUNT_PATTERN = re.compile(r"^\+?(?:[0-9]+(?:\.[0-9]{1,2})?|\.[0-9]{1,2})$")


@dataclass(frozen=True)
class ExcelError:
    """Represents an Excel cell error without depending on an Excel runtime."""

    code: str


@dataclass(frozen=True)
class SourceRow:
    row_number: int
    cashier: object
    description: object
    amount: object
    transaction_id: object = None
    quantity: object = 1
    additional_values: tuple[object, ...] = ()


@dataclass(frozen=True)
class ReviewRecord:
    row_number: int
    transaction_id: str
    cashier: str
    description: str
    reason: str


@dataclass
class Summary:
    counts: dict[str, int] = field(default_factory=dict)
    amounts: dict[str, Decimal] = field(default_factory=dict)
    donations_counted: int = 0
    donation_lines: int = 0
    accepted_lines: int = 0
    rejected_lines: int = 0
    missing_cashier_lines: int = 0
    reviews: list[ReviewRecord] = field(default_factory=list)


def normalize_text(value: object) -> str:
    if value is None or isinstance(value, ExcelError):
        return ""
    text = str(value).replace("\u00a0", " ").replace("\t", " ").strip()
    return re.sub(r" {2,}", " ", text)


def _qualifies(description: str) -> bool:
    return bool(_DESCRIPTION_PATTERN.fullmatch(description))


def _valid_cashier(value: object) -> tuple[bool, str]:
    if (
        value is None
        or isinstance(value, (bool, date, datetime, ExcelError))
        or not normalize_text(value)
    ):
        return False, ""
    return True, normalize_text(value)


def _has_source_value(value: object) -> bool:
    return isinstance(value, ExcelError) or (
        value is not None and bool(normalize_text(value))
    )


def _amount_in_cents(value: object) -> Decimal | None:
    if (
        value is None
        or isinstance(value, (bool, date, datetime, ExcelError))
    ):
        return None
    if isinstance(value, str):
        text = value.strip()
        if not _TEXT_AMOUNT_PATTERN.fullmatch(text):
            return None
    elif not isinstance(value, (int, float, Decimal)):
        return None
    try:
        amount = Decimal(value) if isinstance(value, Decimal) else Decimal(str(value))
    except (InvalidOperation, ValueError):
        return None
    if not amount.is_finite() or amount <= 0 or amount > MAX_AMOUNT:
        return None
    if amount * 100 != (amount * 100).to_integral_value():
        return None
    return amount.quantize(Decimal("0.01"))


def _cashier_reason(value: object) -> str:
    if isinstance(value, ExcelError):
        return "Cashier identifier contains an Excel error."
    if value is None or not normalize_text(value):
        return "Cashier identifier is blank."
    return "Cashier identifier uses an unsupported value type."


def _amount_reason(value: object) -> str:
    if isinstance(value, ExcelError):
        return "Donation amount contains an Excel error."
    if value is None or (isinstance(value, str) and not value.strip()):
        return "Donation amount is blank."
    if isinstance(value, str):
        if not _TEXT_AMOUNT_PATTERN.fullmatch(value.strip()) or Decimal(value.strip()) <= 0:
            return "Donation amount is malformed, not positive, or has fractions of a cent."
        return "Donation amount is outside the supported numeric range."
    if isinstance(value, (bool, date, datetime)) or not isinstance(value, (int, float, Decimal)):
        return "Donation amount uses an unsupported value type."
    number = Decimal(str(value))
    if not number.is_finite() or number > MAX_AMOUNT:
        return "Donation amount is outside the supported numeric range."
    if number <= 0:
        return "Donation amount must be greater than zero."
    return "Donation amount has fractions of a cent."


def calculate(rows: Iterable[SourceRow]) -> Summary:
    """Calculate cashier totals independently from the VBA implementation."""
    records = tuple(rows)
    result = Summary()
    transaction_cashiers: dict[str, str] = {}
    invalid_transactions: set[str] = set()
    signatures = Counter(
        tuple((type(value), value) for value in (
            row.cashier, row.description, row.amount, row.transaction_id,
            row.quantity, *row.additional_values,
        ))
        for row in records
        if normalize_text(row.transaction_id) and _qualifies(normalize_text(row.description))
    )
    duplicate_transactions = {
        normalize_text(signature[3][1])
        for signature, count in signatures.items()
        if count > 1
    }
    invalid_transactions.update(duplicate_transactions)

    for row in records:
        transaction_id = normalize_text(row.transaction_id)
        if not transaction_id:
            continue

        valid_cashier, cashier = _valid_cashier(row.cashier)
        if not valid_cashier:
            invalid_transactions.add(transaction_id)
        elif transaction_id in transaction_cashiers:
            if transaction_cashiers[transaction_id] != cashier:
                invalid_transactions.add(transaction_id)
        else:
            transaction_cashiers[transaction_id] = cashier

        description = normalize_text(row.description)
        if _qualifies(description):
            if _amount_in_cents(row.amount) is None:
                invalid_transactions.add(transaction_id)
        elif (
            isinstance(row.description, ExcelError)
            or not description
            or "holiday food bank" in description.casefold()
        ):
            invalid_transactions.add(transaction_id)

    counted_transactions: set[str] = set()
    for row in records:
        if not any(
            _has_source_value(value)
            for value in (
                row.cashier,
                row.description,
                row.amount,
                row.transaction_id,
                row.quantity,
                *row.additional_values,
            )
        ):
            continue
        description = normalize_text(row.description)
        cashier_valid, cashier = _valid_cashier(row.cashier)
        transaction_id = normalize_text(row.transaction_id)
        reason_parts: list[str] = []
        if not cashier_valid:
            reason_parts.append(_cashier_reason(row.cashier))

        description_malformed = False
        if isinstance(row.description, ExcelError):
            reason_parts.append("Item Description contains an Excel error.")
            description_malformed = True
        elif row.description is not None and not isinstance(row.description, str):
            reason_parts.append("Item Description is not text.")
            description_malformed = True

        if _qualifies(description):
            result.donation_lines += 1
            if not cashier_valid:
                result.missing_cashier_lines += 1

            amount = _amount_in_cents(row.amount)
            if amount is None:
                reason_parts.append(_amount_reason(row.amount))

            if isinstance(row.transaction_id, (bool, ExcelError)):
                reason_parts.append("Transaction ID uses an unsupported value.")
            if transaction_id and transaction_id in invalid_transactions:
                if transaction_id in duplicate_transactions:
                    reason_parts.append("Duplicate source rows share the transaction ID.")
                reason_parts.append(
                    "Transaction has invalid donation lines or conflicting cashiers."
                )

            if not reason_parts:
                is_new_donation = not transaction_id or transaction_id not in counted_transactions
                if transaction_id:
                    counted_transactions.add(transaction_id)
                result.counts[cashier] = result.counts.get(cashier, 0) + int(is_new_donation)
                result.donations_counted += int(is_new_donation)
                result.amounts[cashier] = result.amounts.get(cashier, Decimal("0")) + amount
                if result.amounts[cashier] > MAX_AMOUNT:
                    raise OverflowError("Cashier donation total exceeds the supported range.")
                result.accepted_lines += 1
            else:
                result.rejected_lines += 1
                result.reviews.append(
                    ReviewRecord(
                        row_number=row.row_number,
                        transaction_id=transaction_id,
                        cashier=cashier,
                        description=description,
                        reason=" ".join(reason_parts),
                    )
                )
        elif (
            description_malformed
            or not description
            or "holiday food bank" in description.casefold()
        ):
            if not description_malformed and not description:
                reason_parts.append(
                    "Item Description is blank; donation status cannot be confirmed."
                )
            elif not description_malformed and "holiday food bank" in description.casefold():
                reason_parts.append(
                    "Description resembles a campaign donation but does not match the required description."
                )
            result.reviews.append(
                ReviewRecord(
                    row_number=row.row_number,
                    transaction_id=transaction_id,
                    cashier=cashier,
                    description=description,
                    reason=" ".join(reason_parts),
                )
            )

    if result.donation_lines != result.accepted_lines + result.rejected_lines:
        raise AssertionError("Donation line reconciliation failed.")
    if sum(result.counts.values()) != result.donations_counted:
        raise AssertionError("Donation count reconciliation failed.")
    if sum(result.amounts.values(), Decimal("0")) > MAX_AMOUNT:
        raise OverflowError("Grand donation total exceeds the supported range.")
    result.counts = dict(sorted(result.counts.items()))
    result.amounts = dict(sorted(result.amounts.items()))
    return result
