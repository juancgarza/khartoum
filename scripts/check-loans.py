#!/usr/bin/env python3
"""Compare Blood Wasm against decimal ledger entries, one payment at a time."""
from datetime import date
from decimal import Decimal as D, localcontext, ROUND_HALF_UP
from pathlib import Path
import json
import math
import subprocess

ROOT = Path(__file__).resolve().parents[1]
CASES = {}


def expect(formula, expected):
    if formula in CASES and not math.isclose(CASES[formula], float(expected), abs_tol=1e-9):
        raise AssertionError((formula, CASES[formula], expected))
    CASES[formula] = float(expected)


def ledger(rate, n, amount, balloon, advance):
    # Calculate the payment from two trial ledgers. The balance changes
    # linearly with the instalment. No powers or annuity formulas required.
    def last(payment):
        balance = amount
        for _ in range(n):
            if advance:
                balance += payment
            balance += balance * rate
            if not advance:
                balance += payment
        return balance

    payment = -(last(0) + balloon) / (last(1) - last(0))
    assert abs(last(payment) + balloon) < D("1e-25")
    balance = amount
    principal, interest = [], []
    for period in range(n):
        if advance and period == 0:
            charge = D(0)
        else:
            charge = balance * rate
        interest.append(-charge)
        principal.append(payment + charge)
        balance += payment + charge
    end = balance * (1 + rate) if advance else balance
    assert abs(end + balloon) < D("1e-25")
    return payment, principal, interest


def loan(rate, n, amount, balloon, advance):
    payment, principal, interest = ledger(rate, n, amount, balloon, advance)
    r = format(rate, 'f')
    tail = f"{n},{amount},{balloon},{advance}"
    expect(f"PMT({r},{tail})", payment)
    # Conversion to a double loses information at the extreme end of
    # an amortization schedule, so test the inverses on ordinary loans.
    if abs(rate) * n <= 5:
        inst = format(payment, '.16g')
        expect(f"PV({r},{n},{inst},{balloon},{advance})", amount)
        expect(f"FV({r},{n},{inst},{amount},{advance})", balloon)
        expect(f"NPER({r},{inst},{amount},{balloon},{advance})", n)
        # Choose a starting point close to the schedule being inverted.
        # Some cash flows have several real roots. Separately exercise
        # rejected guesses and branch selection in finance_array_tests.
        guess = max(D("0.01"), rate * D("0.8"))
        expect(f"RATE({n},{inst},{amount},{balloon},{advance},{guess})", rate)

    for t in sorted({1, 2, n // 2, n - 1, n}):
        expect(f"PPMT({r},{t},{tail})", principal[t-1])
        expect(f"IPMT({r},{t},{tail})", interest[t-1])
    if balloon == 0 and rate > 0:
        for lo, hi in [(1, 1), (2, 2), (1, n), (1, n // 2), (n // 2, n), (n-1, n), (2.2, 4.8)]:
            for op, entries in [("CUMPRINC", principal), ("CUMIPMT", interest)]:
                expect(f"{op}({r},{n},{amount},{lo},{hi},{advance})",
                       sum(entries[math.ceil(lo)-1:math.floor(hi)]))


def bond(frequency, periods, settlement, basis, coupon, rate):
    """Build dated coupons forwards. Discount each payment to the settlement."""
    origin = date(2024, 1, 15)

    def coupon_date(n):
        year, month = divmod(n * (12 // frequency), 12)
        return date(2024 + year, month + 1, 15)

    def serial(day):
        return (day - date(1899, 12, 30)).days

    # None of these dates falls on a month-end, so 30US and 30E agree.
    if basis in (0, 4):
        elapsed = (settlement.month - origin.month) * 30 + settlement.day - origin.day
    else:
        elapsed = (settlement - origin).days
    if basis == 1:
        length = D((coupon_date(1) - origin).days)
    else:
        length = D(365 if basis == 3 else 360) / frequency
    args = f"{serial(settlement)},{serial(coupon_date(periods))}"
    expect(f"COUPDAYBS({args},{frequency},{basis})", elapsed)
    expect(f"COUPDAYS({args},{frequency},{basis})", length)
    expect(f"COUPNCD({args},{frequency},{basis})", serial(coupon_date(1)))
    expect(f"COUPPCD({args},{frequency},{basis})", serial(origin))
    expect(f"COUPNUM({args},{frequency},{basis})", periods)

    accrued = D(elapsed) / length
    per_coupon = 100 * coupon / frequency
    multiplier = 1 + rate / frequency
    value = weight = D(0)
    for n in range(1, periods + 1):
        cash = per_coupon + (100 if n == periods else 0)
        t = n - accrued
        discount = 1 + t * rate / frequency if periods == 1 else multiplier ** t
        value += cash / discount
        weight += cash * t / discount
    price = value - accrued * per_coupon
    duration = weight / value / frequency
    expect(f"PRICE({args},{coupon},{rate},100,{frequency},{basis})", price)
    expect(f"YIELD({args},{coupon},{price:.16g},100,{frequency},{basis})", rate)
    expect(f"DURATION({args},{coupon},{rate},{frequency},{basis})", duration)
    expect(f"MDURATION({args},{coupon},{rate},{frequency},{basis})", duration / multiplier)


def equipment(cost, salvage, life):
    """Post expenses to the asset account one year at a time."""
    inputs = f"{cost},{salvage},{life}"
    rate = (1 - (salvage / cost)**(D(1) / life)).quantize(D(".001"), rounding=ROUND_HALF_UP)
    for months in (4, 7, 12):
        book = cost
        for n in range(1, life + 1 + int(months != 12)):
            active = months if n == 1 else 12 - months if n > life else 12
            charge = book * rate * active / 12
            expect(f"DB({inputs},{n},{months})", charge)
            book -= charge

    for factor in (D(1), D("1.5"), D(2), D("2.5")):
        for fixed in (0, 1):
            book = cost
            expenses = []
            for n in range(life):
                charge = book * factor / life
                if not fixed:
                    charge = max(charge, (book - salvage) / (life - n))
                charge = min(book - salvage, charge)
                if fixed:
                    expect(f"DDB({inputs},{n+1},{factor})", charge)
                expenses.append(charge)
                book -= charge
            assert book >= salvage and (fixed or book == salvage)
            for start in (0, 1, life // 2, life - 1):
                for end in sorted({start + 1, life, D(start) + D(".75")}):
                    full = sum(expenses[start:int(end)])
                    part = expenses[int(end)] * (end - int(end)) if end < life else 0
                    expect(f"VDB({inputs},{start},{end},{factor},{fixed})", full + part)


with localcontext() as ctx:
    ctx.prec = 45
    for life in (4, 7, 10, 36):
        for residual in (D(0), D(300), D(20000)):
            equipment(D(24000), residual, life)
    for freq in (1, 2, 4):
        for count in (1, 7 * freq):
            for convention in range(5):
                for day in (date(2024, 1, 15), date(2024, 2, 6), date(2024, 3, 14)):
                    for coupon, y in (("0", "0.0525"), ("0.085", "0.03")):
                        bond(freq, count, day, convention, D(coupon), D(y))


with localcontext() as ctx:
    ctx.prec = 240
    for periods in (12, 36, 360):
        for advance in (0, 1):
            for residual in (D(0), D(-500), D(3000)):
                for rate in ("-0.001", "0", "0.000000000001", "0.005", "0.01", "0.1", "0.8"):
                    loan(D(rate), periods, D(90000), residual, advance)

    for rate in (D("0.002"), D("0.06"), D("0.13")):
        for payments in [(-2500, 800, 1200, 700), (500, 0, -600, 50, 75), (-10, 0, 0, 11)]:
            dates = [44000, 44023, 44103, 44890, 45266][:len(payments)]
            data = "{" + ";".join(map(str, payments)) + "}"
            when = "{" + ";".join(map(str, dates)) + "}"
            balance = D(0)
            for amount in reversed(payments):
                balance = (balance + amount) / (1 + rate)
            expect(f"NPV({rate},{data})", balance)
            discounted = sum(a / (1 + rate)**(D(t - dates[0]) / 365) for a, t in zip(payments, dates))
            expect(f"XNPV({rate},{data},{when})", discounted)
            invested = sum(-a / (1 + rate)**t for t, a in enumerate(payments) if a < 0)
            income = sum(a * D("1.04")**t for t, a in enumerate(reversed(payments)) if a > 0)
            expect(f"MIRR({data},{rate},0.04)", (income / invested)**(D(1) / (len(payments)-1)) - 1)

WORKER = r"""
const {engine,runBloodWorkbook,bloodResults}=require('./model-node.cjs').loadModel();
const cases=JSON.parse(require('node:fs').readFileSync(0,'utf8'));
const lines=cases.map((f,i)=>i*16384+'\t='+f);
const sheet=runBloodWorkbook(engine,'T\tData\n'+lines.join('\n'),46000);
console.log(JSON.stringify(Array.from(bloodResults(sheet),c=>[c.id,c.type,c.text])));
"""
output = json.loads(subprocess.check_output(
    ["node", "-e", WORKER], cwd=ROOT/"khartoum/web", input=json.dumps(list(CASES)), text=True))
assert len(output) == len(CASES), (len(output), len(CASES))
errors = []
for index, ((formula, expected), (key, tag, result)) in enumerate(zip(CASES.items(), output)):
    if key != index*16384 or tag != 1 or not math.isclose(float(result), expected, rel_tol=2e-9, abs_tol=1e-7):
        errors.append((formula, expected, result))
if errors:
    raise AssertionError((len(errors), errors[:10]))
print(f"{len(CASES)} Blood Wasm results matched the decimal loan, bond, depreciation and cash-flow ledgers.")
