"""Cross-check the worksheet SQP method with SciPy using analytic derivatives."""
import json
import sys

import numpy as np
from scipy.optimize import minimize


def check(i, test):
    target = np.array(test["target"])
    w, c = np.array(test["squared"]), np.array(test["linear"])
    coupled = test["coupled"]
    x = np.array(test["result"]["x"])

    def objective(p):
        d = p-target
        return 7 + w @ (d*d) + coupled*d.sum()**2 + c @ d

    def gradient(p):
        d = p-target
        return 2*w*d + 2*coupled*d.sum() + c

    def constraint(item):
        a, q = np.array(item["a"]), item["curvature"]
        return dict(type="eq" if item["equality"] else "ineq",
                    fun=lambda p: item["bound"] - a @ (p-target) - q * np.sum((p-target)**2),
                    jac=lambda p: -a - 2*q*(p-target))

    bounds = list(zip(test["lower"], test["upper"]))
    constraints = list(map(constraint, test["constraints"]))
    # Infeasible seeds can stall an SLSQP line search. The oracle has no
    # access to the worksheet's reported point when selecting initial guesses.
    for start in (test["start"], np.mean(bounds, axis=1), np.zeros_like(target)):
        result = minimize(objective, start, jac=gradient, method="SLSQP", bounds=bounds,
                          constraints=constraints, options={"maxiter": 500, "ftol": 1e-10})
        if result.success:
            break
    assert result.success, (i, result.message)
    np.testing.assert_allclose(x, result.x, atol=5e-5, rtol=0, err_msg=str(i))
    np.testing.assert_allclose([objective(x), test["result"]["value"]*test["sign"]],
                               result.fun, atol=8e-7, rtol=0, err_msg=str(i))
    for value, (lo, hi) in zip(x, bounds):
        assert lo <= value <= hi, (i, value)
    for cond in constraints:
        gap = cond["fun"](x)
        assert (abs(gap) if cond["type"] == "eq" else -gap) <= 1e-7, (i, gap)


cases = json.load(sys.stdin)
for index, problem in enumerate(cases):
    check(index, problem)
print(len(cases), "solutions, objective values and feasibility matched SciPy SLSQP")
