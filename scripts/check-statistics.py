#!/usr/bin/env python3
"""Cross-check the release Blood Wasm with NumPy and SciPy. No timings."""
import json
import math
import subprocess
from pathlib import Path

import numpy as np
from scipy import special, stats

CASES = {}


def check(formula, expected):
    assert math.isfinite(expected), formula
    CASES[formula] = float(expected)


for a,b in [(.5, .5), (.8, 4), (2, 3), (8, 20), (50, 12)]:
    for x in [.001, .2, .5, .98]:
        check(f"BETA.DIST({x},{a},{b},TRUE)", stats.beta.cdf(x,a,b))
        check(f"BETA.DIST({x},{a},{b},FALSE)", stats.beta.pdf(x,a,b))
        check(f"BETA.INV({x},{a},{b})", stats.beta.ppf(x,a,b))
        check(f"GAMMA.DIST({x},{a},{b},TRUE)", stats.gamma.cdf(x,a,scale=b))
        check(f"GAMMA.INV({x},{a},{b})", stats.gamma.ppf(x,a,scale=b))
for scale in [.01, .5, 1, 10, 100]:
    for shape in [.25, 1, 2, 5, 12]:
        for ratio in [.00001, .2, 1, 3]:
            x = ratio*scale
            check(f"WEIBULL.DIST({x},{shape},{scale},FALSE)", stats.weibull_min.pdf(x, shape, scale=scale))
            prob = stats.weibull_min.cdf(x, shape, scale=scale)
            check(f"WEIBULL.DIST({x},{shape},{scale},TRUE)/{prob}", 1)
# Normalize before comparison. The general absolute tolerance would
# otherwise accept a zero result for every small tail probability.
for df in (1, 2, 3, 5, 10):
    for p in (1e-20, 1e-60, 1e-100):
        quantile = stats.t.isf(p, df)
        check(f"T.INV.2T({2*p},{df})", quantile)
        check(f"T.INV({p},{df})", -quantile)
        check(f"T.DIST.RT({quantile},{df})/{p}", stats.t.sf(quantile, df)/p)
    for p in (0.50003, 0.5000003):
        check(f"T.INV({p},{df})*1000000", stats.t.ppf(p, df)*1e6)
for x in (1e-50, 1e-100, 1e-140):
    for a, b in ((0.5, 0.5), (1, 8), (2, 25)):
        q = special.betaincinv(a, b, x)
        check(f"BETA.INV({x},{a},{b})/{q}", 1)

for df in [1, 2, 9, 100]:
    for x in [.002, .2, 1.5, 3, 12]:
        check(f"T.DIST(-{x},{df},TRUE)", stats.t.cdf(-x,df))
        check(f"T.DIST.RT({x},{df})", stats.t.sf(x,df))
        check(f"T.DIST({x},{df},FALSE)", stats.t.pdf(x,df))
        check(f"CHISQ.DIST.RT({x},{df})", stats.chi2.sf(x,df))
        check(f"F.DIST({x},{df},8,FALSE)", stats.f.pdf(x,df,8))
        check(f"F.DIST.RT({x},{df},8)", stats.f.sf(x,df,8))
    for p in [.001, .05, .7, .99]:
        check(f"T.INV({p},{df})", stats.t.ppf(p,df))
        check(f"T.INV.2T({p},{df})", stats.t.isf(p/2,df))
        check(f"F.INV.RT({p},{df},7)", stats.f.isf(p,df,7))
        check(f"F.INV({p},{df},7)", stats.f.ppf(p,df,7))
        check(f"CONFIDENCE.T({p},2,{df+1})", 2*stats.t.isf(p/2,df)/math.sqrt(df+1))
for p in [.03, .25, .5, .86]:
    for k in [0, 1, 4, 9, 25]:
        check(f"BINOM.DIST({k},25,{p},FALSE)", stats.binom.pmf(k,25,p))
        check(f"BINOM.DIST({k},25,{p},TRUE)", stats.binom.cdf(k,25,p))
        check(f"BINOM.DIST.RANGE(25,{p},{k},25)", stats.binom.sf(k-1,25,p))
        check(f"NEGBINOM.DIST({k},4,{p},TRUE)", stats.nbinom.cdf(k,4,p))
        check(f"NEGBINOM.DIST({k},4,{p},FALSE)", stats.nbinom.pmf(k,4,p))
        check(f"HYPGEOM.DIST({k},30,50,100,TRUE)", stats.hypergeom.cdf(k,100,50,30))
    check(f"BINOM.INV(100,{p},0.9)", stats.binom.ppf(.9,100,p))
# At every exact boundary the inverse must return the first k with CDF >= alpha.
for trials in (1,2,3,8,20,32,50):
    partial = 0
    for k in range(trials):
        partial += math.comb(trials,k)
        check(f"BINOM.INV({trials},0.5,{partial}/2^{trials})", k)
for trials in (14,40,50):
    for p in (.001, .37, .8, .999):
        for k in [0, 1, trials//2, trials-2, trials-1]:
            check(f"BINOM.DIST({k},{trials},{p},TRUE)", stats.binom.cdf(k,trials,p))
# Check both sides of the support, tails and parameters supplied as arrays.
for k in [0, 1, 4, 5, 9]:
    for population,good,draw in [(20,8,4),(10,8,4),(20,0,4),(20,10,0)]:
        for cumulative,func in [('TRUE',stats.hypergeom.cdf),('FALSE',stats.hypergeom.pmf)]:
            check(f"HYPGEOM.DIST({k},{draw},{good},{population},{cumulative})", func(k,population,good,draw))
for mean in [0, .1, 2, 30, 1000, 1000000]:
    for k in [0, 1, 3, int(mean), int(mean+math.sqrt(mean)), int(mean+3*math.sqrt(mean))]:
        check(f"POISSON.DIST({k},{mean},TRUE)", stats.poisson.cdf(k,mean))
        check(f"POISSON.DIST({k},{mean},FALSE)", stats.poisson.pmf(k,mean))
for shape in [125000, 1000000, 5000000000]:
    for sd in [-7, -3, -1, 0, 1, 3, 7]:
        x = shape+sd*math.sqrt(shape)
        check(f"GAMMA.DIST({x},{shape},1,TRUE)",stats.gamma.cdf(x,shape))
        check(f"CHISQ.DIST.RT({2*x},{2*shape})",stats.chi2.sf(2*x,2*shape))
    for p in [.005, .5, .995]:
        check(f"CHISQ.INV.RT({p},{2*shape})",stats.chi2.isf(p,2*shape))
for i,k in enumerate([0,1,2,3],1):
    for j,p in enumerate([.1,.5,.9],1):
        check(f"INDEX(BINOM.DIST({{0;1;2;3}},3,{{0.1,0.5,0.9}},FALSE),{i},{j})",stats.binom.pmf(k,3,p))
for i,x in enumerate([.01,.5,.99],1):
    for j,a in enumerate([.25,1,3],1):
        check(f"INDEX(BETA.INV({{0.01;0.5;0.99}},{{0.25,1,3}},4,2,7),{i},{j})",stats.beta.ppf(x,a,4,loc=2,scale=5))
for x in [.1, 1, 1.99, 2, 5, 10, 11.9, 12, 20, 100]:
    for n in [0, 1, 2, 7, 24, 32]:
        for op, fn in [('J',special.jv),('K',special.kv),('I',special.iv),('Y',special.yv)]:
            check(f"BESSEL{op}({x},{n})", fn(n,x))

a, b = [4,7,9,12], [8,2,5,11]
arrays = "{4;7;9;12},{8;2;5;11}"
check(f"T.TEST({arrays},2,1)", stats.ttest_rel(a,b).pvalue)
check(f"T.TEST({arrays},2,2)", stats.ttest_ind(a,b).pvalue)
check(f"T.TEST({arrays},2,3)", stats.ttest_ind(a,b,equal_var=False).pvalue)
check(f"CHISQ.TEST({{5;12;13}},{{10;10;10}})", stats.chisquare([5,12,13]).pvalue)
# Each INDEX checks a real element of one array call, including ties,
# nonmonotonic requests and row-by-column broadcasting.
for i, tails in enumerate([1, 2], 1):
    for j, result in enumerate([stats.ttest_rel(a,b), stats.ttest_ind(a,b),
                                stats.ttest_ind(a,b,equal_var=False)], 1):
        check(f"INDEX(T.TEST({arrays},{{1;2}},{{1,2,3}}),{i},{j})", result.pvalue*tails/2)
for i, mu in enumerate([4, 6, 8, 10], 1):
    for j, sigma in enumerate([1, 2, 5], 1):
        check(f"INDEX(Z.TEST({{4;7;9;12}},{{4;6;8;10}},{{1,2,5}}),{i},{j})",
              stats.norm.cdf((mu-np.mean(a))*math.sqrt(len(a))/sigma))
observations = np.array([[11, 8, 6], [4, 7, 9]])
expected = np.array([[9, 9, 7], [6, 6, 8]])
chi = np.sum((observations-expected)**2/expected)
check("CHISQ.TEST({11,8,6;4,7,9},{9;9;7;6;6;8})", stats.chi2.sf(chi, 2))
check("CHISQ.TEST({11;8;6;4;7;9},{9,9,7;6,6,8})", stats.chi2.sf(chi, 5))
keys = np.array([7, 1, 3, 7, 2, 8, 8, 8, 4, 4, 1])
data = "{" + ";".join(str(n) for n in keys) + "}"
for i, target in enumerate([8, 1, 4, 2, 3, 7], 1):
    for j, order in enumerate([-keys, keys], 1):
        for function, method in [("RANK.AVG", "average"), ("RANK.EQ", "min")]:
            check(f"INDEX({function}({{8;1;4;2;3;7}},{data},{{0,1}}),{i},{j})",
                  stats.rankdata(order,method=method)[keys == target][0])
for i, trim in enumerate([0,.2,.33,.4,.5,.6,.91], 1):
    check(f"INDEX(TRIMMEAN({data},{{0,0.2,0.33,0.4,0.5,0.6,0.91}}),1,{i})",
          stats.trim_mean(keys,trim/2))
points = np.array([3, 1, 8, 1, -2, 0, 7])
mass = np.array([.2, .12, .08, .04, .2, .06, .3])
for i, lo in enumerate([-4,-2,-1,0,1,4,7,8,12], 1):
    for j, hi in enumerate([-2,0,1,3,7,10], 1):
        check("INDEX(PROB({3;1;8;1;-2;0;7},{0.2;0.12;0.08;0.04;0.2;0.06;0.3},"
              "{-4;-2;-1;0;1;4;7;8;12},{-2,0,1,3,7,10}),"+f"{i},{j})",
              mass[(points>=lo)&(points<=hi)].sum())
fit = stats.linregress(a, b)
for i, point in enumerate([-4, 1, 9, 12, 25], 1):
    check(f"INDEX(FORECAST.LINEAR({{-4,1,9,12,25}}+1E13,{{8;2;5;11}},{{4;7;9;12}}+1E13),1,{i})",
          fit.intercept+fit.slope*point)

x = np.array([[1,2],[2,3],[1,5],[4,3],[2,1]])
y = np.array([4,10,8,13,9])
design = np.column_stack((np.ones(len(y)),x))
weights = np.linalg.lstsq(design,y,rcond=None)[0]
resid = np.sum((y-design @ weights)**2)
stderr = np.sqrt(np.diag(np.linalg.inv(design.T @ design))*resid/2)
for i in range(3):
    for row, vector in enumerate((weights,stderr),1):
        check(f"INDEX(LINEST({{4;10;8;13;9}},{{1,2;2,3;1,5;4,3;2,1}},TRUE,TRUE),{row},{i+1})",vector[2-i])

# A full-rank square design leaves no residual degrees of freedom.
for constant in (False, True):
    raw = np.array([[1,4,0],[1,3,2],[1,2,7]])
    data = "{4,0;3,2;2,7}" if constant else "{1,4,0;1,3,2;1,2,7}"
    for name,z in (("LINEST",np.array([7,3,13])),("LOGEST",np.log([7,3,13]))):
        exact = f"{name}({{7;3;13}},{data},{str(constant).upper()},TRUE)"
        vector = np.linalg.solve(raw,z)[::-1]
        for j, value in enumerate(vector,1):
            check(f"INDEX({exact},1,{j})", np.exp(value) if name=="LOGEST" else value)
            check(f"INDEX({exact},2,{j})",0)
        center = z.mean() if constant else 0
        check(f"INDEX({exact},3,1)",1)
        check(f"INDEX({exact},3,2)",0)
        check(f"INDEX({exact},4,2)",0)
        check(f"INDEX({exact},5,1)",np.sum((z-center)**2))
        check(f"INDEX({exact},5,2)",0)

# Correlated columns are reported in their original (reversed) slots. Use
# the reduced design for the oracle so a minimum-norm split cannot mask an
# incorrect effective rank, intercept error, residual or F statistic.
fit = "LINEST({4;10;8;13;9},{1,2,2,1;2,4,3,1;1,2,5,1;4,8,3,1;2,4,1,1},TRUE,TRUE)"
for row, vector in enumerate((weights,stderr),1):
    for j, v in enumerate([0,vector[2],0,vector[1],vector[0]],1):
        check(f"INDEX({fit},{row},{j})",v)
explained = np.var(y)*len(y)-resid
for row, pair in enumerate([(explained/(explained+resid),np.sqrt(resid/2)),
                            (explained/resid,2),(explained,resid)],3):
    for j, v in enumerate(pair,1):
        check(f"INDEX({fit},{row},{j})",v)
for k in range(5):
    check(f"INDEX(TREND({{4;10;8;13;9}},{{1,2,2;2,4,3;1,2,5;4,8,3;2,4,1}}),{k+1},1)",design[k]@weights)

worker = """
const {engine,runBloodWorkbook,bloodResults}=require('./model-node.cjs').loadModel();
const fs=require('node:fs'), cases=JSON.parse(fs.readFileSync(0,'utf8'));
const lines=cases.map((f,i)=>i*16384+'\\t='+f);
const result=runBloodWorkbook(engine,'T\\tData\\n'+lines.join('\\n'),46000);
console.log(JSON.stringify(Array.from(bloodResults(result),c=>[c.id,c.type,c.text])));
"""
output = json.loads(subprocess.check_output(
    ["node", "-e", worker], cwd=Path(__file__).resolve().parents[1]/"khartoum/web",
    input=json.dumps(list(CASES)), text=True))
assert len(output) == len(CASES)
errors = []
for index, ((formula,expected),(key,tag,result)) in enumerate(zip(CASES.items(),output)):
    if key!=index*16384 or tag!=1 or not math.isclose(float(result), expected, rel_tol=2e-8, abs_tol=1e-9):
        errors.append((formula,expected,result))
if errors:
    raise AssertionError(errors)
print(f"{len(CASES)} Blood Wasm results matched SciPy and NumPy.")
