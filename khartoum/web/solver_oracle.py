"""Create repeatable bounded worksheet cases with HiGHS reference objectives."""

import json
import sys

import numpy as np
from scipy.optimize import Bounds, LinearConstraint, milp

rng = np.random.default_rng(4302)
examples = []
for trial in range(160):
    n = 2+trial % 7
    positive = trial % 3 != 0
    modes = np.zeros(n, dtype=int)
    if trial % 4 == 1:
        modes[:] = 2
    elif trial % 4 == 2:
        modes[:] = 1
    elif trial % 4 == 3:
        modes = rng.integers(0, 3, n)
        modes[:2] = [0, 1]
    lb = np.where((modes == 2) | positive, 0, -4)
    ub = np.where(modes == 2, 1, rng.integers(3, 9, n))
    seed = rng.integers(lb, ub+1)
    cost = rng.integers(-5, 12, n)
    if trial % 5 == 3:
        cost = cost / 3
    constraints = rng.integers(-4, 6, (3+n, n))
    target = constraints @ seed
    rel = rng.choice([1, 3], size=len(target))
    if trial % 5 == 0:
        rel[0] = 2
    gap = rng.integers(0, 9, len(rel))
    rhs = target + np.where(rel == 1, gap, np.where(rel == 3, -gap, 0))
    direction = 1+trial//4 % 2
    sign = -1 if direction == 1 else 1
    answer = milp(sign*cost, integrality=(modes > 0).astype(int), bounds=Bounds(lb, ub),
                  constraints=LinearConstraint(constraints, np.where(rel == 1, -np.inf, rhs),
                                               np.where(rel == 3, np.inf, rhs)),
                  options={"mip_rel_gap": 0.0})
    assert answer.success, (trial, answer)
    examples.append(dict(cost=cost.tolist(), domains=modes.tolist(), nonnegative=positive, direction=direction,
                         a=constraints.tolist(), b=rhs.tolist(), relations=rel.tolist(), lower=lb.tolist(),
                         upper=ub.tolist(), initial=seed.tolist(), optimum=sign*answer.fun))
json.dump(examples, sys.stdout)
