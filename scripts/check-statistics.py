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
x = np.array([[1,2],[2,3],[1,5],[4,3],[2,1]])
y = np.array([4,10,8,13,9])
design = np.column_stack((np.ones(len(y)),x))
weights = np.linalg.lstsq(design,y,rcond=None)[0]
resid = np.sum((y-design @ weights)**2)
stderr = np.sqrt(np.diag(np.linalg.inv(design.T @ design))*resid/2)
for i in range(3):
    for row, vector in enumerate((weights,stderr),1):
        check(f"INDEX(LINEST({{4;10;8;13;9}},{{1,2;2,3;1,5;4,3;2,1}},TRUE,TRUE),{row},{i+1})",vector[2-i])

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
