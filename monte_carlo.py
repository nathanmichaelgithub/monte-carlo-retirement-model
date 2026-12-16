"""
John Opal - Monte Carlo retirement simulation
=============================================
Reads every input from the Assumptions tab of John_Opal_Retirement_Model.xlsx,
so the Excel model and this script always use the same numbers.

Method (all figures in today's money, i.e. real terms):
  * Monthly returns for global equity and global bonds are drawn from a
    correlated lognormal distribution (equity vol, bond vol, correlation from
    the Assumptions tab).
  * The Assumptions-tab returns are treated as EXPECTED (average) annual
    returns, so the average across all paths should match the Excel answer.
    That is the model check. The median path is lower because of
    volatility drag.
  * Each pot keeps its own mix (SIPP 60/40, ISA 80/20), rebalanced monthly,
    with fees taken monthly. Contributions are paid at the end of each month.
  * In retirement the pots are treated as one portfolio with the mix they
    have at 65 (as in Excel). Income is withdrawn at the end of each year. The State Pension
    (if switched on) is paid from State Pension age and reduces what is taken
    from the pots.
  * For each path we also solve for the level income that would empty the
    pots exactly at 100 on that path ("sustainable income").

Usage:  python monte_carlo.py John_Opal_Retirement_Model.xlsx [retirement_age]
"""
import sys
import numpy as np
import openpyxl


def load_inputs(path, retire_age=None):
    ws = openpyxl.load_workbook(path, data_only=True)["Assumptions"]
    v = lambda ref: ws[ref].value
    inp = dict(
        retire_age=retire_age if retire_age is not None else v("B7"),
        start_age=45.75,                      # 1 Jul 2026 vs DOB 3 Oct 1980
        end_age=v("B10"),
        eq_r=v("B13"), bond_r=v("B14"), fee=v("B16"),
        sp=v("B19"), sp_age=v("B20"), sp_on=v("B21"),
        pots=[dict(name="SIPP", bal=v("B25"), contrib=v("C25"), w=v("D25")),
              dict(name="ISA", bal=v("B26"), contrib=v("C26"), w=v("D26"))],
        eq_vol=v("B31"), bond_vol=v("B32"), rho=v("B33"),
        n_sims=int(v("B34")), seed=int(v("B35")),
    )
    # Months of saving, same rule as the Excel model (231 at 65)
    inp["n_save"] = int(round((inp["retire_age"] - inp["start_age"]) * 12))
    inp["n_years"] = int(inp["end_age"] - inp["retire_age"])
    return inp


def simulate(inp):
    rng = np.random.default_rng(inp["seed"])
    N, ns, ny = inp["n_sims"], inp["n_save"], inp["n_years"]
    T = ns + 12 * ny

    # Correlated monthly log-returns for equity and bonds
    sd = np.array([inp["eq_vol"], inp["bond_vol"]]) / np.sqrt(12)
    mu = np.log(1 + np.array([inp["eq_r"], inp["bond_r"]])) / 12 - sd ** 2 / 2
    cov = np.array([[sd[0] ** 2, inp["rho"] * sd[0] * sd[1]],
                    [inp["rho"] * sd[0] * sd[1], sd[1] ** 2]])
    L = np.linalg.cholesky(cov)
    z = rng.standard_normal((N, T, 2)) @ L.T
    asset = np.exp(mu + z) - 1                               # simple monthly returns
    fee_m = (1 + inp["fee"]) ** (1 / 12) - 1

    # Monthly growth factor for each pot (rebalanced mix, less fees)
    g = np.stack([1 + p["w"] * asset[..., 0] + (1 - p["w"]) * asset[..., 1] - fee_m
                  for p in inp["pots"]], axis=-1)            # (N, T, 2)

    # ---- Accumulation ----
    bal = np.tile([p["bal"] for p in inp["pots"]], (N, 1)).astype(float)
    contrib = np.array([p["contrib"] for p in inp["pots"]], float)
    for t in range(ns):
        bal = bal * g[:, t] + contrib
    at_ret = bal.copy()

    # ---- Retirement ----
    # At retirement the two pots are treated as one portfolio with the mix
    # they have at 65 (about 72% equity), rebalanced - the same assumption as
    # the blended 3.77% in the Excel Income tab.
    years = np.arange(ny)
    ages = inp["retire_age"] + years
    sp_paid = np.where((ages >= inp["sp_age"]) & (inp["sp_on"] == 1), inp["sp"], 0.0)

    # Sustainable income per path: end balance is linear in income,
    # End(X) = A - X*B  ->  X = A / B  (solved on the combined pot)
    comb_growth = np.empty((N, ny))
    w0 = at_ret / at_ret.sum(1, keepdims=True)
    for y in range(ny):
        m0 = ns + 12 * y
        comb_growth[:, y] = (w0 * g[:, m0:m0 + 12].prod(1)).sum(1)  # pot-weighted
    def run_drawdown(income):
        """Combined-pot path for a level total income (array of length N)."""
        b = at_ret.sum(1).copy()
        path = np.empty((N, ny + 1)); path[:, 0] = b
        alive = np.ones(N, bool)
        for y in range(ny):
            b = b * comb_growth[:, y] - np.maximum(income - sp_paid[y], 0)
            alive &= b >= -1e-6
            b = np.maximum(b, 0)
            path[:, y + 1] = b
        return path, alive

    # Discount factors along each path
    cum = np.cumprod(comb_growth, axis=1)                    # growth to end of year y
    pv_factor = 1 / cum                                      # value at 65 of £1 at end of y
    A = at_ret.sum(1) + (sp_paid * pv_factor).sum(1)         # pot + value of State Pension
    B = pv_factor.sum(1)
    sustainable = A / B
    return dict(at_ret=at_ret, sustainable=sustainable, run_drawdown=run_drawdown,
                sp_paid=sp_paid, ages=np.append(ages, inp["end_age"]))


def closed_form(inp):
    """Excel-equivalent deterministic answer, used as the model check."""
    out = []
    for p in inp["pots"]:
        r = p["w"] * inp["eq_r"] + (1 - p["w"]) * inp["bond_r"] - inp["fee"]
        i = (1 + r) ** (1 / 12) - 1
        n = inp["n_save"]
        out.append(p["bal"] * (1 + i) ** n + p["contrib"] * ((1 + i) ** n - 1) / i)
    return np.array(out)


def pct(a, q):
    return float(np.percentile(a, q))


def summarise(inp, res, plan_income):
    tot = res["at_ret"].sum(1)
    _, alive = res["run_drawdown"](np.full(inp["n_sims"], plan_income))
    s = res["sustainable"]
    return dict(
        retire_age=inp["retire_age"],
        pot_mean=tot.mean(), pot_p10=pct(tot, 10), pot_p50=pct(tot, 50), pot_p90=pct(tot, 90),
        sipp_mean=res["at_ret"][:, 0].mean(), isa_mean=res["at_ret"][:, 1].mean(),
        sipp_p10=pct(res["at_ret"][:, 0], 10), sipp_p50=pct(res["at_ret"][:, 0], 50),
        sipp_p90=pct(res["at_ret"][:, 0], 90),
        isa_p10=pct(res["at_ret"][:, 1], 10), isa_p50=pct(res["at_ret"][:, 1], 50),
        isa_p90=pct(res["at_ret"][:, 1], 90),
        inc_p10=pct(s, 10), inc_p25=pct(s, 25), inc_p50=pct(s, 50), inc_p90=pct(s, 90),
        inc_mean=s.mean(), plan_income=plan_income, p_success=alive.mean(),
    )


if __name__ == "__main__":
    path = sys.argv[1] if len(sys.argv) > 1 else "John_Opal_Retirement_Model.xlsx"
    age = float(sys.argv[2]) if len(sys.argv) > 2 else None
    inp = load_inputs(path, age)
    res = simulate(inp)
    cf = closed_form(inp)
    print(f"Retire at {inp['retire_age']}, {inp['n_sims']:,} paths, seed {inp['seed']}")
    print(f"Check - SIPP mean {res['at_ret'][:,0].mean():,.0f} vs Excel {cf[0]:,.0f}")
    print(f"Check - ISA  mean {res['at_ret'][:,1].mean():,.0f} vs Excel {cf[1]:,.0f}")
    s = res["sustainable"]
    for q in (10, 25, 50, 75, 90):
        print(f"Sustainable income P{q}: £{pct(s, q):,.0f}")
