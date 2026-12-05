"""Formulas for Calc!J23 through Calc!J43 in an event-study workbook.

J23 is written as STDEV.S. Excel stores that as _xlfn.STDEV.S.
J33 is the sample standard deviation of the stock's excess return over the index.
STDEV.S on a difference of those two ranges does not calculate, so J33 uses an explicit sample-variance formula.
"""

from openpyxl import load_workbook

FORMULAS = {
    23: (
        "Pre-event standard deviation of the stock's daily returns",
        "=STDEV.S(B11:B30)",
        "0.00%",
    ),
    24: (
        "Event-day stock-minus-sector gap, divided by that standard deviation",
        "=ABS(G31)/(J23*100)",
        "0.00",
    ),
    26: (
        "Stock return over the short post-event window",
        "=Inputs_Prices!B32/Inputs_Prices!B29-1",
        "0.00%",
    ),
    27: (
        "Sector return over the short post-event window",
        "=Inputs_Prices!D32/Inputs_Prices!D29-1",
        "0.00%",
    ),
    28: (
        "Stock minus sector, short post-event window, percentage points",
        "=(J26-J27)*100",
        "0.00",
    ),
    29: (
        "Stock return from the event day to the first checkpoint",
        "=Inputs_Prices!B41/Inputs_Prices!B31-1",
        "0.00%",
    ),
    30: (
        "Index return from the event day to the first checkpoint",
        "=Inputs_Prices!C41/Inputs_Prices!C31-1",
        "0.00%",
    ),
    31: (
        "Sector return from the event day to the first checkpoint",
        "=Inputs_Prices!D41/Inputs_Prices!D31-1",
        "0.00%",
    ),
    32: (
        "Stock daily return on the first checkpoint day",
        "=Inputs_Prices!B41/Inputs_Prices!B40-1",
        "0.00%",
    ),
    33: (
        "Standard deviation of the stock's daily excess return over the index, pre-event window, in percentage points",
        "=SQRT(SUMPRODUCT((B11:B30-C11:C30-(SUM(B11:B30)-SUM(C11:C30))/COUNT(B11:B30))^2)/(COUNT(B11:B30)-1))*100",
        "0.00",
    ),
    34: (
        "Event-day stock-minus-index gap, divided by that standard deviation",
        "=ABS(F31)/J33",
        "0.00",
    ),
    35: (
        "Last pre-event day, stock minus sector, percentage points",
        "=(B30-D30)*100",
        "0.00",
    ),
    36: (
        "Stock return from the event day to the second checkpoint",
        "=Inputs_Prices!B43/Inputs_Prices!B31-1",
        "0.00%",
    ),
    37: (
        "Stock daily return on the day after the first checkpoint",
        "=B42",
        "0.00%",
    ),
    38: (
        "Stock daily return on the second checkpoint day",
        "=B43",
        "0.00%",
    ),
    39: (
        "Stock return from the event day to the long checkpoint",
        "=Inputs_Prices!B62/Inputs_Prices!B31-1",
        "0.00%",
    ),
    40: (
        "Index return from the event day to the long checkpoint",
        "=Inputs_Prices!C62/Inputs_Prices!C31-1",
        "0.00%",
    ),
    41: (
        "Sector return from the event day to the long checkpoint",
        "=Inputs_Prices!D62/Inputs_Prices!D31-1",
        "0.00%",
    ),
    42: (
        "Stock minus index, event day to the long checkpoint, percentage points",
        "=(J39-J40)*100",
        "0.00",
    ),
    43: (
        "Stock minus sector, event day to the long checkpoint, percentage points",
        "=(J39-J41)*100",
        "0.00",
    ),
}


def main(path):
    wb = load_workbook(path)
    calc = wb["Calc"]
    for row, (label, formula, fmt) in FORMULAS.items():
        calc.cell(row, 9, label)
        cell = calc.cell(row, 10, formula)
        cell.number_format = fmt
    wb.save(path)


if __name__ == "__main__":
    raise SystemExit("Record only. Do not run this against an existing workbook.")
