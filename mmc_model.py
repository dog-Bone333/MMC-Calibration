"""Bai & Wierzbicki (2010), DOI 10.1007/s10704-009-9422-8.
Eq.24 general form; Eq.32 with c_theta_c=1 and c3=c_theta_s is V1 MMC3.
"""

import numpy as np

MODEL_VERSION = "BW2010_MMC3_EQ32_V1"
SOURCE = "https://doi.org/10.1007/s10704-009-9422-8"


class ModelDomainError(ValueError):
    pass


def mmc_general(
    eta,
    lode,
    c1,
    c2,
    ctheta_s,
    A,
    n,
    *,
    c_eta=0.0,
    eta0=0.0,
    ctheta_c=1.0,
    invalid="raise",
):
    eta, lode = np.broadcast_arrays(
        np.asarray(eta, dtype=float), np.asarray(lode, dtype=float)
    )
    if invalid not in ("raise", "nan"):
        raise ValueError("invalid must be raise or nan")
    if (
        not np.all(np.isfinite([c1, c2, ctheta_s, A, n, c_eta, eta0, ctheta_c]))
        or c1 < 0
        or min(c2, ctheta_s, A, n, ctheta_c) <= 0
    ):
        raise ModelDomainError(
            "Finite parameters required; c1>=0 and c2,c_theta_s,c_theta_c,A,n>0"
        )
    z = np.pi * lode / 6
    gamma = np.sqrt(3) / (2 - np.sqrt(3)) * (1 / np.cos(z) - 1)
    ax = np.where(lode >= 0, 1.0, ctheta_c)
    factor = (
        (A / c2) * (1 - c_eta * (eta - eta0)) * (ctheta_s + (ax - ctheta_s) * gamma)
    )
    bracket = np.sqrt((1 + c1 * c1) / 3) * np.cos(z) + c1 * (eta + np.sin(z) / 3)
    base = factor * bracket
    ok = (
        np.isfinite(eta)
        & np.isfinite(lode)
        & (np.abs(lode) <= 1)
        & (factor > 0)
        & (bracket > 0)
        & np.isfinite(base)
    )
    with np.errstate(over="ignore", invalid="ignore", divide="ignore"):
        result = np.where(ok, np.exp(-np.log(np.where(ok, base, np.nan)) / n), np.nan)
    ok &= np.isfinite(result) & (result > 0)
    if invalid == "raise" and not np.all(ok):
        raise ModelDomainError(
            "MMC undefined/nonfinite: require |Lode|<=1 and positive hardening/fracture factors"
        )
    return np.where(ok, result, np.nan)


def fracture_strain(eta, lode, parameters, A, n, *, invalid="raise"):
    """计算 V1 MMC3 断裂应变；parameters 依次为 c1、c2、c3。"""
    c1, c2, c3 = parameters
    return mmc_general(eta, lode, c1, c2, c3, A, n, invalid=invalid)


def plane_stress_lode(eta):
    """Signed instantaneous eta determines Lode uniquely, not average-history Lode."""
    eta = np.asarray(eta, dtype=float)
    if np.any(~np.isfinite(eta)) or np.any(abs(eta) > 2 / 3 + 1e-12):
        raise ModelDomainError("Plane stress requires signed eta in [-2/3,2/3]")
    eta = np.clip(eta, -2 / 3, 2 / 3)
    xi = -13.5 * eta * (eta * eta - 1 / 3)
    return 1 - 2 / np.pi * np.arccos(np.clip(xi, -1, 1))


def plane_stress_principal_branches(eta):
    """Two in-plane principal permutations, normalized q=1, same invariants."""
    eta = np.asarray(eta, dtype=float)
    plane_stress_lode(eta)
    d = np.sqrt(np.maximum(0, 4 / 3 - 3 * eta * eta))
    a = (3 * eta + d) / 2
    b = (3 * eta - d) / 2
    zero = np.zeros_like(a)
    return np.stack([a, b, zero], axis=-1), np.stack([b, a, zero], axis=-1)
