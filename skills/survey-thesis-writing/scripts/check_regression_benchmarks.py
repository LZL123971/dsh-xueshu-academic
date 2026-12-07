"""Check OLS and binary Logit on fixed, in-memory simulation benchmarks."""

import json

import numpy as np
import statsmodels.api as sm


def main():
    seed = 20261206
    sample_size = 2000
    rng = np.random.default_rng(seed)
    predictor = rng.normal(size=sample_size)
    design = sm.add_constant(predictor)

    ols_truth = [2.0, 1.4]
    continuous = design @ ols_truth + rng.normal(size=sample_size)
    ols = sm.OLS(continuous, design).fit()
    np.testing.assert_allclose(ols.params, ols_truth, atol=0.1, rtol=0)

    logit_truth = [-0.3, 1.2]
    probability = 1 / (1 + np.exp(-(design @ logit_truth)))
    binary = rng.binomial(1, probability)
    logit = sm.Logit(binary, design).fit(disp=False)
    if not logit.mle_retvals["converged"]:
        raise RuntimeError("binary Logit benchmark did not converge")
    np.testing.assert_allclose(logit.params, logit_truth, atol=0.18, rtol=0)

    print(json.dumps({
        "data_origin": "simulated_benchmark",
        "seed": seed,
        "sample_size": sample_size,
        "ols": {"expected": ols_truth, "estimated": ols.params.tolist()},
        "binary_logit": {"expected": logit_truth, "estimated": logit.params.tolist()},
    }))


if __name__ == "__main__":
    main()
