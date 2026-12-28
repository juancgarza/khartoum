"""Independent checks on values read directly from the browser's Blood workbook."""

import json
import sys

import numpy as np
from scipy import stats

payload = json.load(sys.stdin)
data = np.asarray(payload["sample"], dtype=float)
reports = payload["results"]
n, k = data.shape
y, x = data[:, 0], data[:, 1:]
alpha = 0.05
checks = 0
failures = []


def check(tool, address, expected):
    global checks
    got = reports[tool].get(address)
    if got is None or not np.isclose(got, expected, rtol=2e-8, atol=2e-10):
        failures.append(f"{tool}!{address} expected {expected}, got {got}")
    checks += 1


def line(tool, row, col, values):
    for i, value in enumerate(values):
        if value is not None:
            check(tool, chr(ord(col) + i) + str(row), value)


for j, a in enumerate(data.T):
    m = a.mean()
    e = stats.t.ppf(1-alpha/2, n-1) * stats.sem(a)
    mode = stats.mode(a, keepdims=False)
    stats_list = [
        m, stats.sem(a), np.median(a), mode.mode if mode.count > 1 else None,
        a.std(ddof=1), a.var(ddof=1), stats.kurtosis(a, bias=False), stats.skew(a, bias=False),
        np.ptp(a), a.min(), a.max(), a.sum(), n, e, m-e, m+e, *np.quantile(a, [.25, .75]),
    ]
    for row, value in enumerate(stats_list, 5):
        if value is not None:
            check("summary", chr(66+j) + str(row), value)
    line("correlation", 5+j, "B", np.corrcoef(data.T)[j, :j+1])
    line("covariance", 5+j, "B", np.cov(data.T, ddof=0)[j, :j+1])
    for i, v in enumerate(a):
        line("rank", i+6, chr(66+4*j), [v, 1+(a > v).sum(), (a < v).sum()/(n-1)])

# Independent fit includes the covariance matrix, ANOVA and residual output.
design = np.column_stack([np.ones(n), x])
beta = np.linalg.lstsq(design, y, rcond=None)[0]
estimated = design @ beta
res = y-estimated
ss_err = res @ res
ss_total = np.sum((y-y.mean())**2)
ss_reg = ss_total-ss_err
p = x.shape[1]
df = n-p-1
f = (ss_reg/p) / (ss_err/df)
r2 = ss_reg/ss_total
for row, value in enumerate([np.sqrt(r2), r2, 1-(1-r2)*(n-1)/df, np.sqrt(ss_err/df), n], 5):
    check("regression", "B"+str(row), value)
line("regression", 13, "B", [p, ss_reg, ss_reg/p, f, stats.f.sf(f, p, df)])
line("regression", 14, "B", [df, ss_err, ss_err/df])
line("regression", 15, "B", [n-1, ss_total])
se = np.sqrt(np.diag(np.linalg.inv(design.T @ design)) * ss_err/df)
for j, b in enumerate(beta):
    t = b/se[j]
    d = stats.t.ppf(1-alpha/2, df) * se[j]
    line("regression", 18+j, "B", [b, se[j], t, 2*stats.t.sf(abs(t), df), b-d, b+d])
for i in range(n):
    line("regression", 24+i, "B", [y[i], estimated[i], res[i], res[i]/np.sqrt(ss_err/(n-1))])

line("anova", 13, "E", stats.f_oneway(*data.T))
for tool, r, start in [("twoWay", 1, 19), ("replicated", 2, 15)]:
    m = n//r
    groups = data.reshape(m, r, k)
    grand = data.mean()
    rows = groups.mean(axis=(1, 2))
    cols = data.mean(axis=0)
    effects = [
        (np.sum((rows-grand)**2)*k*r, m-1),
        (np.sum((cols-grand)**2)*n, k-1)
    ]
    pred = rows[:, None]+cols-grand
    if r > 1:
        effects.append((np.sum((groups.mean(axis=1)-pred)**2)*r, (m-1)*(k-1)))
        err = groups-groups.mean(axis=1, keepdims=True)
        de = m*k*(r-1)
    else:
        err = data-pred
        de = (m-1)*(k-1)
    sse = np.sum(err**2)
    for i, (ss, d) in enumerate(effects):
        f = (ss/d)/(sse/de)
        line(tool, start+i, "B", [ss, d, ss/d, f, stats.f.sf(f, d, de), stats.f.isf(alpha, d, de)])
    line(tool, start+len(effects), "B", [sse, de, sse/de])
    line(tool, start+len(effects)+1, "B", [np.sum((data-grand)**2), data.size-1])

a, b = data.T[:2]
v, w = a.var(ddof=1), b.var(ddof=1)
ratio = v/w
dist = stats.f(n-1, n-1)
tail = dist.sf(ratio) if ratio >= 1 else dist.cdf(ratio)
for row, value in enumerate([ratio, tail, dist.isf(alpha) if ratio >= 1 else dist.ppf(alpha),
                             2*min(dist.sf(ratio), dist.cdf(ratio))], 10):
    check("fTest", "B"+str(row), value)

delta = (a-b).mean()
for tool in ["paired", "pooled", "welch", "zTest"]:
    if tool == "zTest":
        dist = stats.norm()
        statistic = delta/np.sqrt((20+7)/n)
    else:
        if tool == "paired":
            stat = stats.ttest_rel(a, b)
        else:
            stat = stats.ttest_ind(a, b, equal_var=tool == "pooled")
        statistic = stat.statistic
        dof = round(stat.df)  # Analysis ToolPak convention
        dist = stats.t(dof)
        check(tool, "B12", dof)
    err = delta/statistic
    margin = dist.isf(alpha/2)*err
    prob = dist.sf(abs(statistic))
    for row, value in enumerate([err, statistic, prob, dist.isf(alpha), 2*prob, dist.isf(alpha/2)], 13):
        check(tool, "B"+str(row), value)
    check(tool, "B21", delta-margin)
    check(tool, "B22", delta+margin)

limits = np.linspace(y.min(), y.max(), 4)[1:]
hist = np.bincount(np.searchsorted(limits, y), minlength=4)
freq = np.sort(hist)[::-1]
for i, count in enumerate(freq):
    line("histogram", 5+i, "B", [count, freq[:i+1].sum()/n])
    check("histogram", "F"+str(5+i), hist[i])
for tool, values, start in [
    ("average", np.convolve(y, np.ones(3)/3, "valid"), 2),
    ("smooth", [y[0]], 1)
]:
    if tool == "smooth":
        for obs in y[1:-1]:
            values.append(.7*obs+.3*values[-1])
    errors = y[start:]-values
    for i, value in enumerate(values):
        line(tool, i+7+start, "C", [value, errors[i], errors[i]**2])
    check(tool, "D4", np.sqrt(np.mean(errors**2)))
for tool, series in [("fourier", np.fft.fft(y)), ("inverse", y)]:
    for i, z in enumerate(series):
        line(tool, i+5, "C", [z.real, z.imag, abs(z)])
for i, row in enumerate(data[2::3]):
    line("sample", i+5, "B", row)
draws = [reports["random"]["A"+str(row)] for row in range(7, 17)]
assert all(0 <= u < 1 for u in draws) and len(set(draws)) > 1
if failures:
    sys.exit("\n".join(failures)+f"\n{len(failures)} of {checks} checks failed")
print(f"Verified {checks} report values against SciPy and NumPy, plus random draw bounds")
