from __future__ import annotations

import io
import math
import re
import unicodedata
import zipfile
from collections import OrderedDict
from dataclasses import dataclass, field
from datetime import date, datetime, time
from typing import Callable, Mapping, Sequence
from zoneinfo import ZoneInfo

import pandas as pd
from openpyxl import Workbook
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter


MCO_ITEM = "Till Compliance"
SCO_ITEM = "Till Compliance - SCO"
REPORT_TIMEZONE = ZoneInfo("Europe/London")
REPORT_ZOOM = 85

# New-format exports prefix every question header with its ID, e.g. "Q2936 - How many items...".
QUESTION_HEADER_PATTERN = re.compile(r"^\s*(Q\d+)\s+-\s+(.*)$", re.DOTALL)

# Question IDs that only exist in the November 2026 survey. A completed (non-abort) audit with
# none of these answered was almost certainly answered on the previous survey version.
MCO_NEW_SURVEY_QUESTIONS: tuple[str, ...] = ("Q7916", "Q7917", "Q7919", "Q7920", "Q7921")
SCO_NEW_SURVEY_QUESTIONS: tuple[str, ...] = ("Q7922", "Q7923", "Q7924", "Q7925", "Q7928")


# Where an earlier survey version asked a question under a different ID, its answer is used
# for audits that have no answer under the current ID. Q5123 was the October 2026 version of
# Q4449 and was already reported under Q4449 in the October reports.
QUESTION_FALLBACKS: dict[str, tuple[str, ...]] = {
    "Q4449": ("Q5123",),
}


class ReportGenerationError(ValueError):
    """Raised when the uploaded export cannot produce the required reports."""


@dataclass(frozen=True)
class ColumnSpec:
    question_id: str | None
    header: str
    aliases: tuple[str, ...] = ()
    kind: str = "text"
    required: bool = False
    derived: str | None = None


@dataclass
class GenerationResult:
    files: OrderedDict[str, bytes]
    stats: dict[str, int]
    warnings: list[str]
    reporting_label: str
    export_format: str = "unknown"

    def as_zip(self) -> bytes:
        output = io.BytesIO()
        with zipfile.ZipFile(output, "w", compression=zipfile.ZIP_DEFLATED) as archive:
            for filename, contents in self.files.items():
                archive.writestr(filename, contents)
        return output.getvalue()


def meta(header: str, *aliases: str, kind: str = "text") -> ColumnSpec:
    """A system (non-question) column, matched by its column name."""
    return ColumnSpec(
        question_id=None,
        header=header,
        aliases=tuple(aliases) if aliases else (header,),
        kind=kind,
        required=True,
    )


def question(question_id: str, header: str, kind: str = "text") -> ColumnSpec:
    """A survey question column, matched by its question ID in either export format."""
    return ColumnSpec(question_id=question_id, header=header, kind=kind)


# Every question wording seen in the exports, with its question ID. Old-format exports have no
# IDs in their headers, so this is how their columns are matched. The report schemas below add
# their own (client-agreed) wording to this list automatically. New-format exports do not need
# it: IDs are read straight from the headers, so reworded questions keep working there.
KNOWN_QUESTION_TEXTS: tuple[tuple[str, str], ...] = (
    ('Q1', 'Were you able to successfully conduct this audit?'),
    ('Q2', 'Please detail why you were unable to conduct this audit:'),
    ('Q3', 'Please upload a photo of your full receipt showing any visible codes:'),
    ('Q3', 'Please upload your receipt image:'),
    ('Q23', 'Please use this space to explain anything unusual about your visit or to clarify any detail of your report:'),
    ('Q68', 'Was the SCO Coordinator wearing a name badge?'),
    ('Q68', 'Was the cashier who served you wearing a name badge?'),
    ('Q2450', 'Did anything unusual occur on the audit, or do you need to clarify any detail of your report:'),
    ('Q2852', 'Please input the time you entered the store:'),
    ('Q2853', 'Did you find all the primary items on the shopping list?'),
    ('Q2854', "If 'No', what were you unable to find?"),
    ('Q2855', 'Select the first item you purchased:'),
    ('Q2856', 'Please enter the displayed price of the first item:'),
    ('Q2857', 'Select the second item you purchased:'),
    ('Q2858', 'Please enter the displayed price of the second item:'),
    ('Q2859', 'Select the third item you purchased:'),
    ('Q2860', 'Please enter the displayed price of the third item:'),
    ('Q2861', 'Select the fourth item you purchased:'),
    ('Q2862', 'Please enter the displayed price of the fourth item:'),
    ('Q2876', 'How many manned checkouts does the store have?'),
    ('Q2877', 'How many manned checkouts were open as you joined the queue?'),
    ('Q2878', 'How many people were queuing behind the till belt (across all open manned checkouts)?'),
    ('Q2881', 'How many manned checkouts had coinage/money roll(s) left visible on any of the checkouts?'),
    ('Q2882', 'How many closed manned checkouts had their till gates open?'),
    ('Q2883', 'What number till did you get served at?'),
    ('Q2884', 'What time did you get served?'),
    ('Q2885', 'Was a carrier bag available for your to pick up & leave in your trolley or did you have to ask the cashier for one?'),
    ('Q2886', 'Was the colleague that served you wearing a headset?'),
    ('Q2887', 'Was the colleague that served you wearing a name badge?'),
    ('Q2888', 'Was the colleague that served you wearing Lidl uniform?'),
    ('Q2889', 'Did the colleague wait for the belt to be fully loaded and greet you?'),
    ('Q2890', 'Did the colleague review the queue e.g. react if another till is required to open?'),
    ('Q2891', 'Did the colleague engage with you?'),
    ('Q2892', "Did the colleague place the trolley in the 'best' loading position"),
    ('Q2893', 'What did the cashier do with the items left in the trolley?'),
    ('Q2894', 'Did the colleague ask you whether you are a Lidl Plus member?'),
    ('Q2895', 'Did the colleague thank you for shopping with them and say goodbye?'),
    ('Q2896', 'Were you given the correct change?'),
    ('Q2897', 'If not, what was the discrepancy?'),
    ('Q2898', 'Were you charged for all items?'),
    ('Q2899', "If 'No', which items were you not charged for?"),
    ('Q2935', 'Were you charged for the correct items and the correct quantity of each item in your basket?'),
    ('Q2936', 'How many items were incorrectly charged?'),
    ('Q2937', 'Please select the first item that you were incorrectly charged for:'),
    ('Q2938', 'Input the price you were incorrectly charged for the first item:'),
    ('Q2939', 'Please select the second item that you were incorrectly charged for:'),
    ('Q2945', 'Input the price you were incorrectly charged for the second item:'),
    ('Q2946', 'Please select the third item that you were incorrectly charged for:'),
    ('Q2947', 'Input the price you were incorrectly charged for the third item:'),
    ('Q2948', 'Please select the fourth item that you were incorrectly charged for:'),
    ('Q2949', 'Input the price you were incorrectly charged for the fourth item:'),
    ('Q2958', 'Please input the total value of receipt:'),
    ('Q2960', 'Input the total value of items not charged for:'),
    ('Q2961', 'Please input the total difference of the items incorrectly charged:'),
    ('Q2968', 'Please input the store code from the receipt:'),
    ('Q2969', 'Please input the transaction code from the receipt:'),
    ('Q2970', 'Were there any self-scan checkout tills in the store?'),
    ('Q3073', 'Was there a trolley available?'),
    ('Q3074', 'Please detail the exact amount you paid with, the total of the shop, the change you received back and the discrepancy (including whether this was more or less than you should have received):'),
    ('Q3076', 'Were you overcharged or undercharged for the first item:'),
    ('Q3077', 'Were you overcharged or undercharged for the second item:'),
    ('Q3078', 'Were you overcharged or undercharged for the third item:'),
    ('Q3079', 'Were you overcharged or undercharged for the fourth item:'),
    ('Q3170', 'Please confirm the total amount of VAT you paid on your purchases:'),
    ('Q3211', 'Did you show the letter of authorisation at this site?'),
    ('Q3212', 'Please detail why you showed the letter of authorisation'),
    ('Q4107', 'Please upload a photo of your trolley, before you are at the till, which clearly shows all items you are purchasing:'),
    ('Q4439', 'Please confirm the number on the Self-scan till you used:'),
    ('Q4440', 'Was the SCO coordinator present at the time of the audit?'),
    ('Q4449', 'Did the SCO till trigger an intervention (require a SCO Coordinator to assist)?'),
    ('Q4451', 'Was the SCO Coordinator wearing a Lidl uniform?'),
    ('Q4451', 'Was the cashier wearing a Lidl uniform?'),
    ('Q4452', 'Was the SCO Coordinator wearing a yellow gilet?'),
    ('Q4452', 'Was the cashier wearing a high-vis vest?'),
    ('Q4453', 'Was the SCO Coordinator wearing a headset?'),
    ('Q4453', 'Was the cashier wearing a headset?'),
    ('Q4454', 'Was the SCO Coordinator wearing a body worn camera?'),
    ('Q4454', 'Was the cashier wearing a body worn camera?'),
    ('Q4455', 'Were there carrier bags available at the SCO till?'),
    ('Q4456', 'How many SCO tills were open?'),
    ('Q4457', 'If there were more than 7 SCO tills open, how many SCO co-ordinators were present?'),
    ('Q4586', 'Did you make up the rest of your basket from items in list 3 to total at or below £7.50:'),
    ('Q4586', 'Did you make up the rest of your basket from items in list 4 to total around £7.50:'),
    ('Q4587', 'Were you charged for all the other items in your basket from the briefing documents list 3?'),
    ('Q4589', 'Please detail the product, the displayed cost and the charged cost:'),
    ('Q4767', 'Inventory'),
    ('Q4768', 'Did the SCO Coordinator ensure the duplicate item was correctly charged for?'),
    ('Q4768', 'Did the cashier ensure the duplicate item was correctly charged for?'),
    ('Q4769', 'Please explain what the SCO Coordinator did:'),
    ('Q4769', 'Please explain what the cashier did:'),
    ('Q4770', 'SCO Cashier / Customer Service'),
    ('Q5123', 'When you placed your items on the till, did it trigger an intervention for the cashier to respond to?'),
    ('Q6365', 'Please confirm the product name of the duplicate item that was not scanned:'),
    ('Q7682', 'Were you acknowledged by a member of staff at either the entrance or the till?'),
    ('Q7683', 'How attentive and friendly were the staff you interacted with?'),
    ('Q7684', 'How easy was it to find the required item and complete your purchase?'),
    ('Q7685', 'How would you rate the store’s cleanliness, stock presentation and signage?'),
    ('Q7686', 'Overall, how would you rate your experience?'),
    ('Q7687', 'Based on this visit, would you return to or recommend this store?'),
    ('Q7712', 'Additional Service Questions'),
    ('Q7916', 'Was there a clean basket available?'),
    ('Q7917', 'What time did you start queuing?'),
    ('Q7918', 'How many customers were in the queue for the self checkouts?'),
    ('Q7919', 'Was the colleague scanning items at an appropriate speed for you?'),
    ('Q7920', 'Was the checkout area you were using clean of debris and rubbish?'),
    ('Q7921', 'Did the store have each of the following items in the bakery section?'),
    ('Q7922', 'Is there 1 SCO Coordinator per 7 SCOs?'),
    ('Q7923', 'How many self checkouts does the store have?'),
    ('Q7924', 'Did the SCO Coordinator engage politely with customers?'),
    ('Q7925', 'Was the SCO area (scales, scanner, bagging area) used clean and free of debris and rubbish?'),
    ('Q7926', 'Did the SCO Coordinator resolve the intervention within 30 seconds?'),
    ('Q7927', 'How long did you have to wait?'),
    ('Q7928', 'Did the SCO Coordinator engage with you? (e.g. greet, smile…)'),
)


# Column order and headings follow "Lidl MCO Template.xlsx" (survey from November 2026).
MCO_SCHEMA: tuple[ColumnSpec, ...] = (
    meta("order_internal_id"),
    meta("order_schedule_type"),
    meta("client_name"),
    meta("internal_id"),
    meta("site_internal_id"),
    meta("order_end_date", "order_end_date", "end_date", kind="date"),
    meta("site_name"),
    meta("site_address_1"),
    meta("site_address_2"),
    meta("site_address_3"),
    meta("site_post_code"),
    meta("submitted_date", kind="date"),
    meta("approval_date", kind="date"),
    meta("item_to_order"),
    meta("date_of_visit", kind="date"),
    meta("time_of_visit", "time_of_visit_local", "time_of_visit", kind="time"),
    meta("survey_score", kind="percent"),
    meta("site_code", kind="number"),
    meta("primary_result"),
    ColumnSpec(None, "primary_result", aliases=("primary_result",), required=True, derived="result_initial"),
    question("Q1", "Were you able to successfully conduct this audit?"),
    question("Q2", "Please detail why you were unable to conduct this audit:"),
    question("Q3", "Please upload a photo of your full receipt showing any visible codes:"),
    question("Q2968", "Please input the store code from the receipt:", "number"),
    question("Q2969", "Please input the transaction code from the receipt:", "number"),
    question("Q2852", "Please input the time you entered the store:", "time"),
    question("Q3073", "Was there a clean trolley available?"),
    question("Q7916", "Was there a clean basket available?"),
    question("Q2853", "Did you find all the primary items on the shopping list?"),
    question("Q2854", "If 'No', what were you unable to find?"),
    question("Q2855", "Select the first item you purchased:"),
    question("Q2856", "Please enter the displayed price of the first item:", "number"),
    question("Q2857", "Select the second item you purchased:"),
    question("Q2858", "Please enter the displayed price of the second item:", "number"),
    question("Q2859", "Select the third item you purchased:"),
    question("Q2860", "Please enter the displayed price of the third item:", "number"),
    question("Q2861", "Select the fourth item you purchased:"),
    question("Q2862", "Please enter the displayed price of the fourth item:", "number"),
    question("Q2876", "How many manned checkouts does the store have?", "number"),
    question("Q2877", "How many manned checkouts were open as you joined the queue?", "number"),
    question(
        "Q2878",
        "How many people were queuing behind the till belt (across all open manned checkouts)?",
        "number",
    ),
    question("Q2890", "If queuing past the till belt, did the colleague open another till?"),
    question("Q7917", "What time did you start queuing?", "time"),
    question("Q7918", "How many customers were in the queue for the self checkouts?", "number"),
    question("Q2882", "How many closed manned checkouts had their till gates open?", "number"),
    question("Q2883", "What number till were you served at?", "number"),
    question("Q2884", "What time were you served?", "time"),
    question("Q2885", "Were there any bags in the bag compartments (plastic or paper)?"),
    question("Q2886", "Was the colleague that served you wearing a headset?"),
    question("Q2887", "Was the colleague that served you wearing a name badge?"),
    question("Q2888", "Was the colleague that served you wearing Lidl uniform?"),
    question("Q2889", "Did the colleague wait for the belt to be fully loaded?"),
    question("Q2891", "Did the colleague greet you?"),
    question("Q2892", "Did the colleague place the trolley in the 'best' loading position"),
    question("Q2893", "What did the cashier do with the items left in the trolley?"),
    question("Q7919", "Was the colleague scanning items at an appropriate speed for you?"),
    question("Q7920", "Was the checkout area you were using clean of debris and rubbish?"),
    question("Q2894", "Did the colleague ask if you had Lidl Plus?"),
    question("Q2895", "Did the colleague thank you when you completed your transaction?"),
    question("Q7921", "Did the store have each of the following items in the bakery section?"),
    question("Q2896", "Were you given the correct change?"),
    question("Q2897", "If not, what was the discrepancy?", "number"),
    question(
        "Q3074",
        "Please detail the exact amount you paid with, the total of the shop, the change you received back "
        "and the discrepancy (including whether this was more or less than you should have received):",
    ),
    question("Q2898", "Were you charged for all items?"),
    question("Q2899", "If 'No', which items were you not charged for?"),
    question("Q4587", "Were you charged for all the other items in your basket from the briefing documents list 3?"),
    question("Q2960", "Input the total value of items not charged for:", "number"),
    question(
        "Q2935",
        "Were you charged for the correct items and the correct quantity of each item in your basket?",
    ),
    question("Q2936", "How many items were incorrectly charged?", "number"),
    question("Q2937", "Please select the first item that you were incorrectly charged for:"),
    question("Q2938", "Input the price you were incorrectly charged for the first item:", "number"),
    question("Q3076", "Were you overcharged or undercharged for the first item:"),
    question("Q2939", "Please select the second item that you were incorrectly charged for:"),
    question("Q2945", "Input the price you were incorrectly charged for the second item:", "number"),
    question("Q3077", "Were you overcharged or undercharged for the second item:"),
    question("Q2946", "Please select the third item that you were incorrectly charged for:"),
    question("Q2947", "Input the price you were incorrectly charged for the third item:", "number"),
    question("Q3078", "Were you overcharged or undercharged for the third item:"),
    question("Q2948", "Please select the fourth item that you were incorrectly charged for:"),
    question("Q2949", "Input the price you were incorrectly charged for the fourth item:", "number"),
    question("Q3079", "Were you overcharged or undercharged for the fourth item:"),
    question("Q4589", "Please detail the product, the displayed cost and the charged cost:"),
    question("Q2961", "Please input the total difference of the items incorrectly charged:", "number"),
    question("Q2958", "Please input the total value of receipt:", "number"),
    question("Q3170", "Please confirm the total amount of VAT you paid on your purchases:", "number"),
    question(
        "Q23",
        "Please use this space to explain anything unusual about your visit or to clarify any detail of your report:",
    ),
)


# Column order and headings follow "Lidl SCO Template.xlsx" (survey from November 2026).
SCO_SCHEMA: tuple[ColumnSpec, ...] = (
    meta("order_internal_id"),
    meta("order_schedule_type"),
    meta("client_name"),
    meta("internal_id"),
    meta("order_end_date", "order_end_date", "end_date", kind="date"),
    meta("site_internal_id"),
    meta("site_name"),
    meta("site_address_1"),
    meta("site_address_2"),
    meta("site_address_3"),
    meta("site_post_code"),
    meta("submitted_date", kind="date"),
    meta("approval_date", kind="date"),
    meta("item_to_order"),
    meta("date_of_visit", kind="date"),
    meta("time_of_visit", "time_of_visit_local", "time_of_visit", kind="time"),
    meta("site_code", kind="number"),
    meta("primary_result"),
    question("Q1", "Were you able to successfully conduct this audit?"),
    question("Q2", "Please detail why you were unable to conduct this audit:"),
    question("Q3", "Please upload your receipt image:"),
    question(
        "Q4107",
        "Please upload a photo of your trolley, before you are at the SCO, which clearly shows all items you are purchasing:",
    ),
    question("Q2968", "Please input the store code from the receipt:", "number"),
    question("Q2969", "Please input the transaction code from the receipt:", "number"),
    question("Q4439", "Please confirm the number on the Self-scan till you used:", "number"),
    question("Q2852", "Please input the time you entered the store:", "time"),
    question("Q4767", "Inventory"),
    question("Q4440", "Was the SCO coordinator present in the SCO area at the time of the audit?"),
    question("Q7923", "How many self checkouts does the store have?", "number"),
    question("Q4456", "How many self checkouts were open as you joined the queue?", "number"),
    question("Q7918", "How many customers were in the queue for the self checkouts?", "number"),
    question(
        "Q2878",
        "How many people were queuing behind the till belt (across all open manned checkouts)?",
        "number",
    ),
    question("Q7922", "Is there 1 SCO Coordinator per 7 SCOs?"),
    question("Q7924", "Did the SCO Coordinator engage politely with customers?"),
    question("Q7925", "Was the SCO area (scales, scanner, bagging area) used clean and free of debris and rubbish?"),
    question("Q4453", "Was the SCO Coordinator wearing a headset?"),
    question("Q4451", "Was the SCO Coordinator wearing a Lidl uniform?"),
    question("Q68", "Was the SCO Coordinator wearing a name badge?"),
    question("Q4452", "Was the SCO Coordinator wearing a yellow gilet?"),
    question("Q4455", "Were there any carrier bags in the bag stands (plastic or paper)?"),
    question("Q7926", "Did the SCO Coordinator resolve the intervention within 30 seconds?"),
    question("Q7927", "How long did you have to wait?"),
    question("Q4449", "Did the SCO till trigger an intervention (require a SCO Coordinator to assist)?"),
    question("Q4768", "Did the SCO Coordinator ensure the duplicate item was correctly charged for?"),
    question("Q4769", "Please explain what the SCO Coordinator did:"),
    question("Q4770", "SCO Cashier / Customer Service"),
    question("Q4454", "Was the SCO Coordinator wearing a body worn camera?"),
    question("Q2958", "Please input the total value of receipt:", "number"),
    question("Q3170", "Please confirm the total amount of VAT you paid on your purchases:", "number"),
    question("Q3211", "Did you show the letter of authorisation at this site?"),
    question("Q3212", "Please detail why you showed the letter of authorisation"),
    question(
        "Q23",
        "Please use this space to explain anything unusual about your visit or to clarify any detail of your report:",
    ),
    question("Q7928", "Did the SCO Coordinator engage with you? (e.g. greet, smile…)"),
)


# Unchanged from the October reports: same columns and headings.
INCORRECT_CHARGE_SCHEMA: tuple[ColumnSpec, ...] = (
    meta("site_name"),
    meta("site_post_code"),
    meta("site_code", kind="number"),
    question("Q2936", "How many items were incorrectly charged?", "number"),
    question("Q2937", "Please select the first item that you were incorrectly charged for:"),
    question("Q2938", "Input the price you were incorrectly charged for the first item:", "number"),
    question("Q3076", "Were you overcharged or undercharged for the first item:"),
    question("Q2939", "Please select the second item that you were incorrectly charged for:"),
    question("Q2945", "Input the price you were incorrectly charged for the second item:", "number"),
    question("Q3077", "Were you overcharged or undercharged for the second item:"),
    question("Q2946", "Please select the third item that you were incorrectly charged for:"),
    question("Q2947", "Input the price you were incorrectly charged for the third item:", "number"),
    ColumnSpec(
        "Q2961",
        "Please input the total difference of the items incorrectly charged:",
        kind="number",
        required=True,
    ),
    question(
        "Q23",
        "Please use this space to explain anything unusual about your visit or to clarify any detail of your report:",
    ),
)


# Abort CSV columns: (output heading, source system column or question ID).
ABORT_COLUMNS: tuple[tuple[str, str], ...] = (
    ("site_name", "site_name"),
    ("site_post_code", "site_post_code"),
    ("site_code", "site_code"),
    ("primary_result", "primary_result"),
    ("Were you able to successfully conduct this audit?", "Q1"),
    ("Please detail why you were unable to conduct this audit:", "Q2"),
)


# Column widths copied from the blank templates.
MCO_WIDTHS: tuple[float, ...] = (
    20.28515625, 9.140625, 13.0, 13.0, 13.0, 10.85546875, 27.5703125, 9.140625,
    13.0, 13.0, 13.0, 12.42578125, 13.0, 9.140625, 12.42578125, 9.5703125,
    13.0, 13.0, 9.140625, 13.0, 13.0, 13.0, 9.5703125, 10.28515625,
    9.5703125, 9.140625, 13.0, 13.0, 13.0, 13.0, 9.5703125, 9.140625,
    9.5703125, 9.140625, 9.5703125, 9.140625, 9.5703125, 13.0, 9.28515625, 13.0,
    9.42578125, 13.0, 13.0, 13.0, 13.0, 9.28515625, 13.0, 9.140625,
    13.0, 13.0, 13.0, 13.0, 13.0, 13.0, 70.140625, 13.0,
    13.0, 9.140625, 9.42578125, 13.0, 9.140625, 9.28515625, 9.140625, 9.42578125,
    9.140625, 9.42578125, 64.85546875, 21.140625, 7.7109375, 41.7109375, 10.28515625, 17.5703125,
    47.7109375, 9.42578125, 15.0, 9.140625, 13.0, 11.0, 9.140625, 13.0,
    13.0, 9.140625, 9.28515625, 13.0, 13.0, 9.140625,
)

SCO_WIDTHS: dict[str, float] = {
    "A": 16.140625,
    "B": 13.0,
    "E": 10.5703125,
    "F": 10.28515625,
    "G": 13.0,
    "O": 14.140625,
    "P": 13.0,
}

# In the SCO template, headings from column AU onwards use Calibri rather than Aptos Narrow.
SCO_HEADER_FONT_OVERRIDES: dict[str, str] = {
    column: "Calibri" for column in ("AU", "AV", "AW", "AX", "AY", "AZ", "BA")
}

INCORRECT_WIDTHS: tuple[float, ...] = (
    27.5703125, 13.0, 9.28515625, 13.0, 26.42578125, 9.28515625, 13.0,
    13.0, 9.28515625, 13.0, 13.0, 9.28515625, 13.0, 13.0,
)


def _normalise_header(value: object) -> str:
    text = unicodedata.normalize("NFKC", str(value or ""))
    text = text.replace("&", " and ").replace("’", "'").casefold()
    return " ".join(re.findall(r"[a-z0-9]+", text))


def _build_text_catalog() -> dict[str, str]:
    catalog: dict[str, str] = {}
    entries = list(KNOWN_QUESTION_TEXTS)
    for schema in (MCO_SCHEMA, SCO_SCHEMA, INCORRECT_CHARGE_SCHEMA):
        entries.extend((spec.question_id, spec.header) for spec in schema if spec.question_id)
    entries.extend((source, heading) for heading, source in ABORT_COLUMNS if source.startswith("Q"))
    for question_id, text in entries:
        key = _normalise_header(text)
        existing = catalog.setdefault(key, question_id)
        if existing != question_id:
            raise RuntimeError(f"Question text {text!r} is listed under both {existing} and {question_id}.")
    return catalog


QUESTION_TEXT_CATALOG: dict[str, str] = _build_text_catalog()


def _column_lookup(df: pd.DataFrame) -> dict[str, list[str]]:
    lookup: dict[str, list[str]] = {}
    for column in df.columns:
        lookup.setdefault(_normalise_header(column), []).append(column)
    return lookup


def _find_column(
    df: pd.DataFrame,
    aliases: Sequence[str],
    lookup: Mapping[str, list[str]] | None = None,
) -> str | None:
    for alias in aliases:
        if alias in df.columns:
            return alias
    lookup = lookup or _column_lookup(df)
    for alias in aliases:
        matches = lookup.get(_normalise_header(alias), [])
        if matches:
            return matches[0]
    return None


def read_export(csv_bytes: bytes) -> pd.DataFrame:
    last_error: Exception | None = None
    for encoding in ("utf-8-sig", "utf-8", "cp1252"):
        try:
            df = pd.read_csv(
                io.BytesIO(csv_bytes),
                dtype=str,
                keep_default_na=False,
                encoding=encoding,
                low_memory=False,
            )
            df.columns = [str(column).lstrip("﻿").strip() for column in df.columns]
            return df
        except UnicodeDecodeError as exc:
            last_error = exc
    raise ReportGenerationError("The uploaded CSV could not be decoded as UTF-8 or Windows-1252.") from last_error


@dataclass
class PreparedExport:
    """The export with every question column renamed to its question ID.

    Questions that appear more than once (an old and a new wording of the same question ID) are
    merged into a single column, taking whichever version each audit answered.
    """

    frame: pd.DataFrame
    export_format: str
    question_sources: dict[str, list[str]] = field(default_factory=dict)


def _is_blank_series(series: pd.Series) -> pd.Series:
    return series.map(_blank)


def prepare_export(source: pd.DataFrame, warnings: list[str]) -> PreparedExport:
    question_sources: OrderedDict[str, list[str]] = OrderedDict()
    system_columns: list[str] = []
    id_headers = 0

    for column in source.columns:
        match = QUESTION_HEADER_PATTERN.match(str(column))
        if match:
            id_headers += 1
            question_id = match.group(1).upper()
        else:
            question_id = QUESTION_TEXT_CATALOG.get(_normalise_header(column))
        if question_id:
            question_sources.setdefault(question_id, []).append(column)
        else:
            system_columns.append(column)

    export_format = "new" if id_headers else "old"
    columns: OrderedDict[str, pd.Series] = OrderedDict(
        (column, source[column]) for column in system_columns
    )
    for question_id, sources in question_sources.items():
        if question_id in columns:
            raise ReportGenerationError(
                f"The export has a system column named '{question_id}', which clashes with a question ID."
            )
        # Later columns hold the newer wording of a question, so they take priority.
        merged = source[sources[-1]]
        answered = ~_is_blank_series(merged)
        conflicts = 0
        for column in reversed(sources[:-1]):
            other = source[column]
            other_answered = ~_is_blank_series(other)
            conflicts += int(
                (answered & other_answered & (merged.astype(str).str.strip() != other.astype(str).str.strip())).sum()
            )
            merged = merged.where(answered, other)
            answered = answered | other_answered
        if conflicts:
            warnings.append(
                f"{conflicts} audit(s) answered more than one version of {question_id} with different answers; "
                f"the newest version ('{sources[-1]}') was used."
            )
        columns[question_id] = merged

    for question_id, fallbacks in QUESTION_FALLBACKS.items():
        for fallback_id in fallbacks:
            if fallback_id not in columns:
                continue
            if question_id not in columns:
                columns[question_id] = columns[fallback_id]
                continue
            current = columns[question_id]
            columns[question_id] = current.where(~_is_blank_series(current), columns[fallback_id])

    return PreparedExport(
        frame=pd.DataFrame(columns, index=source.index),
        export_format=export_format,
        question_sources=dict(question_sources),
    )


def _blank(value: object) -> bool:
    return value is None or (isinstance(value, float) and math.isnan(value)) or str(value).strip() == ""


def _number(value: object) -> int | float | str | None:
    if _blank(value):
        return None
    if isinstance(value, bool):
        return int(value)
    if isinstance(value, (int, float)):
        number = float(value)
    else:
        text = str(value).strip().replace(",", "").replace("£", "")
        try:
            number = float(text)
        except ValueError:
            return str(value)
    if not math.isfinite(number):
        return str(value)
    return int(number) if number.is_integer() else number


def _percentage(value: object) -> float | str | None:
    if _blank(value):
        return None
    text = str(value).strip()
    has_percent = text.endswith("%")
    if has_percent:
        text = text[:-1].strip()
    try:
        number = float(text.replace(",", ""))
    except ValueError:
        return str(value)
    if has_percent or number > 1:
        number /= 100
    return number


def _date(value: object) -> datetime | str | None:
    if _blank(value):
        return None
    parsed = pd.to_datetime(value, errors="coerce", dayfirst=True)
    if pd.isna(parsed):
        return str(value)
    if isinstance(parsed, pd.Timestamp):
        return parsed.to_pydatetime().replace(tzinfo=None)
    return parsed


def _time(value: object) -> time | str | None:
    if _blank(value):
        return None
    if isinstance(value, time):
        return value
    parsed = pd.to_datetime(str(value).strip(), errors="coerce")
    if pd.isna(parsed):
        return str(value)
    return parsed.to_pydatetime().time().replace(microsecond=0)


def _convert_series(series: pd.Series, kind: str) -> pd.Series:
    if kind == "number":
        return series.map(_number)
    if kind == "percent":
        return series.map(_percentage)
    if kind == "date":
        return series.map(_date)
    if kind == "time":
        return series.map(_time)
    return series.map(lambda value: None if _blank(value) else value)


def _describe(spec: ColumnSpec) -> str:
    return f"{spec.question_id} '{spec.header}'" if spec.question_id else f"'{spec.header}'"


def _build_output_frame(
    source: pd.DataFrame,
    schema: Sequence[ColumnSpec],
    report_name: str,
    warnings: list[str],
) -> pd.DataFrame:
    lookup = _column_lookup(source)
    output: OrderedDict[str, pd.Series] = OrderedDict()
    missing_required: list[str] = []

    for index, spec in enumerate(schema):
        output_key = f"{index:03d}:{spec.header}"
        empty = pd.Series([None] * len(source), index=source.index, dtype=object)

        if spec.derived == "result_initial":
            column = _find_column(source, ("primary_result",), lookup)
            if column is None:
                missing_required.append("primary_result")
                output[output_key] = empty
            else:
                output[output_key] = source[column].map(
                    lambda value: str(value).strip().lower()[:1] if not _blank(value) else None
                )
            continue

        if spec.question_id:
            column = spec.question_id if spec.question_id in source.columns else None
        else:
            column = _find_column(source, spec.aliases, lookup)

        if column is None:
            if spec.required:
                missing_required.append(_describe(spec))
            else:
                warnings.append(f"{report_name}: no export column matched {_describe(spec)}; it was left blank.")
            output[output_key] = empty
            continue
        output[output_key] = _convert_series(source[column], spec.kind)

    if missing_required:
        missing_text = ", ".join(sorted(set(missing_required)))
        raise ReportGenerationError(f"{report_name} is missing required source columns: {missing_text}")

    return pd.DataFrame(output, index=source.index)


def _stable_sort(
    frame: pd.DataFrame,
    column: str,
    *,
    numeric: bool,
    warnings: list[str],
    label: str,
) -> pd.DataFrame:
    if column not in frame.columns:
        warnings.append(f"The {label} sort was skipped because its source column was not found.")
        return frame
    if numeric:
        key = pd.to_numeric(frame[column].astype(str).str.strip(), errors="coerce")
    else:
        key = frame[column].map(lambda value: pd.NA if _blank(value) else str(value).strip().casefold())
    temporary = frame.assign(__sort_key=key)
    return temporary.sort_values("__sort_key", kind="mergesort", na_position="last").drop(columns="__sort_key")


def _old_survey_warning(frame: pd.DataFrame, new_questions: Sequence[str], label: str) -> str | None:
    """Flag completed audits that answered none of the November 2026 survey's new questions."""
    present = [column for column in new_questions if column in frame.columns]
    if frame.empty:
        return None
    if not present:
        return (
            f"{label}: none of the questions added to the survey in November 2026 "
            f"({', '.join(new_questions)}) are in this export, so those report columns will be blank."
        )
    unanswered = frame[present].apply(_is_blank_series).all(axis=1)
    if not unanswered.any():
        return None
    rows = frame[unanswered]
    orders = ""
    if "order_internal_id" in rows.columns:
        counts = rows["order_internal_id"].astype(str).str.strip().value_counts()
        orders = " Orders: " + ", ".join(f"{order} ({count})" for order, count in counts.items()) + "."
    return (
        f"{label}: {len(rows)} completed audit(s) were answered on the survey version before November 2026. "
        f"Their answers have been placed in the matching template columns; questions that were added in "
        f"November 2026 did not exist for them and are left blank.{orders}"
    )


def _write_workbook(
    frame: pd.DataFrame,
    schema: Sequence[ColumnSpec],
    *,
    sheet_name: str,
    widths: Sequence[float] | Mapping[str, float],
    font_name: str,
    zoom: int | None,
    header_font_overrides: Mapping[str, str] | None = None,
    hidden_columns: Sequence[str] = (),
) -> bytes:
    workbook = Workbook()
    worksheet = workbook.active
    worksheet.title = sheet_name
    if zoom is not None:
        worksheet.sheet_view.zoomScale = zoom

    if isinstance(widths, Mapping):
        width_map = dict(widths)
    else:
        width_map = {get_column_letter(index): width for index, width in enumerate(widths, start=1)}
    header_font_overrides = header_font_overrides or {}

    font = Font(name=font_name, size=11)
    for column_index, spec in enumerate(schema, start=1):
        letter = get_column_letter(column_index)
        header_font = Font(name=header_font_overrides.get(letter, font_name), size=11)
        if spec.question_id:
            worksheet.cell(1, column_index, spec.question_id)
        worksheet.cell(2, column_index, spec.header)
        worksheet.cell(1, column_index).font = header_font
        worksheet.cell(2, column_index).font = header_font
        if letter in width_map:
            worksheet.column_dimensions[letter].width = width_map[letter]

    for row_index, values in enumerate(frame.itertuples(index=False, name=None), start=3):
        for column_index, value in enumerate(values, start=1):
            cell = worksheet.cell(row_index, column_index, value)
            cell.font = font
            kind = schema[column_index - 1].kind
            if kind == "date" and isinstance(value, (date, datetime)):
                cell.number_format = "mm-dd-yy"
            elif kind == "time" and isinstance(value, time):
                cell.number_format = "h:mm"
            elif kind == "percent" and isinstance(value, (int, float)):
                cell.number_format = "0.00%"

    last_column = get_column_letter(len(schema))
    last_row = max(2, len(frame) + 2)
    worksheet.auto_filter.ref = f"A2:{last_column}{last_row}"
    for column in hidden_columns:
        worksheet.column_dimensions[column].hidden = True
    workbook.active = 0

    output = io.BytesIO()
    workbook.save(output)
    return output.getvalue()


def _abort_csv(frame: pd.DataFrame) -> bytes:
    missing = [source for _, source in ABORT_COLUMNS if source not in frame.columns]
    if missing:
        raise ReportGenerationError(
            "Abort reports are missing required source columns: " + ", ".join(missing)
        )
    output = pd.DataFrame(
        {heading: frame[source].to_numpy() for heading, source in ABORT_COLUMNS},
        columns=[heading for heading, _ in ABORT_COLUMNS],
    )
    text = output.to_csv(index=False, lineterminator="\r\n")
    return text.encode("utf-8-sig")


def encrypt_xlsx(xlsx_bytes: bytes, password: str) -> bytes:
    if not password:
        raise ReportGenerationError("The MD password is empty.")
    try:
        from msoffcrypto.format.ooxml import OOXMLFile
    except ImportError as exc:
        raise ReportGenerationError(
            "msoffcrypto-tool is not installed, so the MD workbooks cannot be encrypted."
        ) from exc

    plain = io.BytesIO(xlsx_bytes)
    encrypted = io.BytesIO()
    OOXMLFile(plain).encrypt(password, encrypted)
    return encrypted.getvalue()


def generate_reports(
    source: pd.DataFrame,
    md_password: str,
    *,
    now: datetime | None = None,
    encryptor: Callable[[bytes, str], bytes] | None = None,
) -> GenerationResult:
    warnings: list[str] = []
    required_core = ("item_to_order", "primary_result")
    missing_core = [column for column in required_core if column not in source.columns]
    if missing_core:
        raise ReportGenerationError(
            "The export is missing required columns: " + ", ".join(missing_core)
        )

    prepared = prepare_export(source, warnings)
    data = prepared.frame

    item_key = data["item_to_order"].map(lambda value: str(value).strip().casefold())
    mco_source = data[item_key == MCO_ITEM.casefold()].copy()
    sco_source = data[item_key == SCO_ITEM.casefold()].copy()
    ignored_count = len(data) - len(mco_source) - len(sco_source)
    if ignored_count:
        warnings.append(
            f"{ignored_count} row(s) were ignored because item_to_order was neither '{MCO_ITEM}' nor '{SCO_ITEM}'."
        )
    if mco_source.empty:
        raise ReportGenerationError(f"No '{MCO_ITEM}' rows were found in the export.")
    if sco_source.empty:
        raise ReportGenerationError(f"No '{SCO_ITEM}' rows were found in the export.")

    mco_sorted = _stable_sort(
        mco_source, "primary_result", numeric=False, warnings=warnings, label="MCO primary_result"
    )
    sco_sorted = _stable_sort(
        sco_source, "primary_result", numeric=False, warnings=warnings, label="SCO primary_result"
    )

    mco_is_abort = mco_sorted["primary_result"].astype(str).str.strip().str.casefold().eq("abort")
    sco_is_abort = sco_sorted["primary_result"].astype(str).str.strip().str.casefold().eq("abort")
    mco_aborts = mco_sorted[mco_is_abort].copy()
    sco_aborts = sco_sorted[sco_is_abort].copy()
    mco_report_source = mco_sorted[~mco_is_abort].copy()
    sco_report_source = sco_sorted[~sco_is_abort].copy()

    for warning in (
        _old_survey_warning(mco_report_source, MCO_NEW_SURVEY_QUESTIONS, "MCO report"),
        _old_survey_warning(sco_report_source, SCO_NEW_SURVEY_QUESTIONS, "SCO report"),
    ):
        if warning:
            warnings.append(warning)

    # These are separate stable sorts, matching the order of operations in the supplied report.
    mco_report_source = _stable_sort(
        mco_report_source, "Q2936", numeric=True, warnings=warnings,
        label="MCO incorrectly charged item count (Q2936)",
    )
    mco_report_source = _stable_sort(
        mco_report_source, "Q2937", numeric=False, warnings=warnings,
        label="MCO first incorrectly charged item (Q2937)",
    )
    mco_report_source = _stable_sort(
        mco_report_source, "Q2961", numeric=True, warnings=warnings,
        label="MCO total charge difference (Q2961)",
    )

    if "Q2961" not in mco_report_source.columns:
        raise ReportGenerationError(
            "The export does not contain Q2961 'Please input the total difference of the items incorrectly charged:'."
        )
    difference_values = pd.to_numeric(mco_report_source["Q2961"].astype(str).str.strip(), errors="coerce")
    zero_discrepancy_source = mco_report_source[difference_values.eq(0)].copy()

    mco_frame = _build_output_frame(mco_report_source, MCO_SCHEMA, "MCO report", warnings)
    sco_frame = _build_output_frame(sco_report_source, SCO_SCHEMA, "SCO report", warnings)
    incorrect_frame = _build_output_frame(
        zero_discrepancy_source,
        INCORRECT_CHARGE_SCHEMA,
        "Incorrect charge discrepancy report",
        warnings,
    )

    mco_xlsx = _write_workbook(
        mco_frame,
        MCO_SCHEMA,
        sheet_name="Sheet1",
        widths=MCO_WIDTHS,
        font_name="Calibri",
        zoom=REPORT_ZOOM,
    )
    sco_xlsx = _write_workbook(
        sco_frame,
        SCO_SCHEMA,
        sheet_name="audits_basic_data_export (18)",
        widths=SCO_WIDTHS,
        font_name="Aptos Narrow",
        zoom=REPORT_ZOOM,
        header_font_overrides=SCO_HEADER_FONT_OVERRIDES,
    )
    incorrect_xlsx = _write_workbook(
        incorrect_frame,
        INCORRECT_CHARGE_SCHEMA,
        sheet_name="Sheet1",
        widths=INCORRECT_WIDTHS,
        font_name="Calibri",
        zoom=None,
    )

    encryptor = encryptor or encrypt_xlsx
    mco_md = encryptor(mco_xlsx, md_password)
    sco_md = encryptor(sco_xlsx, md_password)

    current = now or datetime.now(REPORT_TIMEZONE)
    month_name = current.strftime("%B")
    report_period = current.strftime("%B %y")
    files: OrderedDict[str, bytes] = OrderedDict(
        (
            (f"Lidl MS dataset_wQuestions - {report_period}.xlsx", mco_xlsx),
            (f"Lidl MS dataset_wQuestions - {report_period} MD.xlsx", mco_md),
            (f"Lidl MS SCO dataset_wQuestions - {report_period}.xlsx", sco_xlsx),
            (f"Lidl MS SCO dataset_wQuestions - {report_period} MD.xlsx", sco_md),
            (f"{month_name} - MCO - Aborts.csv", _abort_csv(mco_aborts)),
            (f"{month_name} - SCO - Aborts.csv", _abort_csv(sco_aborts)),
            (f"{month_name}_IncorrectCharge0Discrepency.xlsx", incorrect_xlsx),
        )
    )

    stats = {
        "uploaded_rows": len(source),
        "mco_report_rows": len(mco_report_source),
        "mco_abort_rows": len(mco_aborts),
        "zero_discrepancy_rows": len(zero_discrepancy_source),
        "sco_report_rows": len(sco_report_source),
        "sco_abort_rows": len(sco_aborts),
        "ignored_rows": ignored_count,
    }
    return GenerationResult(
        files=files,
        stats=stats,
        warnings=list(dict.fromkeys(warnings)),
        reporting_label=report_period,
        export_format=prepared.export_format,
    )


def generate_reports_from_csv(
    csv_bytes: bytes,
    md_password: str,
    *,
    now: datetime | None = None,
    encryptor: Callable[[bytes, str], bytes] | None = None,
) -> GenerationResult:
    return generate_reports(
        read_export(csv_bytes),
        md_password,
        now=now,
        encryptor=encryptor,
    )
