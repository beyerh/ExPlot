"""Linear mixed model with a random intercept per subject, fitted by REML, for repeated measures with gaps.

y = X b + Z u + e,  u ~ N(0, s2_subject), e ~ N(0, s2_residual).  With complete data this is the repeated
measures ANOVA that assumes sphericity (compound symmetry); with missing values it keeps every subject's
available values instead of dropping the subject.

Tests use Satterthwaite's degrees of freedom, as the R package lmerTest: for a contrast l of the fixed
effects, df = 2 (l'Cl)^2 / (g' A g), with C the covariance of b, g the gradient of l'Cl over the variance
parameters and A their asymptotic covariance (inverse observed REML information).  F tests of several
contrasts combine the one-df parts as lmerTest does (Fai & Cornelius 1996).
"""
import math

import numpy as np
from scipy import optimize, stats


class MixedError(ValueError):
    pass


class MixedFit:
    def __init__(self, y, X, subjects):
        y = np.asarray(y, float)
        X = np.asarray(X, float)
        codes, subj = np.unique(np.asarray(subjects), return_inverse=True)
        n, p = X.shape
        if np.linalg.matrix_rank(X) < p:
            raise MixedError("the design has an empty combination of factors (no values for it)")
        if n - p < 1:
            raise MixedError("too few values for the model")
        self.y, self.X, self.subj, self.n, self.p = y, X, subj, n, p
        self.n_subjects = len(codes)
        self.counts = np.bincount(subj).astype(float)
        self._fit()

    # H = I + theta Z Z' (V = s2 H); H^-1 x by the Woodbury identity, Z'Z diagonal
    def _hinv(self, M, theta):
        M = np.asarray(M, float)
        w = theta / (1 + theta * self.counts)
        if M.ndim == 1:
            sums = np.bincount(self.subj, weights=M, minlength=len(self.counts))
            return M - (w * sums)[self.subj]
        sums = np.zeros((len(self.counts), M.shape[1]))
        np.add.at(sums, self.subj, M)
        return M - (w[:, None] * sums)[self.subj]

    def _profile(self, theta):
        X, y = self.X, self.y
        HX, Hy = self._hinv(X, theta), self._hinv(y, theta)
        XHX = X.T @ HX
        sign, logdet_xhx = np.linalg.slogdet(XHX)
        b = np.linalg.solve(XHX, X.T @ Hy)
        r = y - X @ b
        rHr = float(r @ self._hinv(r, theta))
        logdet_h = float(np.log1p(theta * self.counts).sum())
        dof = self.n - self.p
        # -2 REML log-likelihood with the residual variance profiled out (constants dropped)
        dev = logdet_h + logdet_xhx + dof * math.log(max(rHr, 1e-300) / dof)
        return dev, b, rHr / dof, XHX

    def _fit(self):
        f = lambda t: self._profile(math.exp(t))[0]
        best_t, best = None, self._profile(0.0)[0]
        grid = np.linspace(-14, 10, 49)
        vals = [f(t) for t in grid]
        i = int(np.argmin(vals))
        if vals[i] < best:
            lo, hi = grid[max(i - 1, 0)], grid[min(i + 1, len(grid) - 1)]
            r = optimize.minimize_scalar(f, bounds=(lo, hi), method="bounded", options={"xatol": 1e-12})
            if r.fun < best:
                best_t, best = r.x, r.fun
        theta = 0.0 if best_t is None else math.exp(best_t)
        dev, b, s2, XHX = self._profile(theta)
        self.theta, self.beta, self.s2_residual = theta, b, s2
        self.s2_subject = theta * s2
        self.reml_deviance = dev
        self.cov_beta = s2 * np.linalg.inv(XHX)
        self._satterthwaite_parts()

    def _satterthwaite_parts(self):
        """Gradients of C over (s2_subject, s2_residual) and the asymptotic covariance A of those two."""
        X, y, s2 = self.X, self.y, self.s2_residual
        C = self.cov_beta
        VinvX = self._hinv(X, self.theta) / s2                 # V^-1 X
        S = len(self.counts)
        Zt_VinvX = np.zeros((S, self.p))
        np.add.at(Zt_VinvX, self.subj, VinvX)                  # Z' V^-1 X
        # dC/dphi = C X'V^-1 dV V^-1 X C, dV = Z Z' (subject) and I (residual)
        self.dC = [C @ (Zt_VinvX.T @ Zt_VinvX) @ C, C @ (VinvX.T @ VinvX) @ C]
        # observed REML information in (s2_subject, s2_residual): P = V^-1 - V^-1 X C X' V^-1
        n = self.n
        Vinv = self._hinv(np.eye(n), self.theta) / s2
        P = Vinv - VinvX @ C @ VinvX.T
        Z = np.zeros((n, S))
        Z[np.arange(n), self.subj] = 1.0
        dV = [Z @ Z.T, np.eye(n)]
        Py = P @ y
        PdV = [P @ d for d in dV]
        info = np.empty((2, 2))
        for i in range(2):
            for j in range(2):
                info[i, j] = -0.5 * np.trace(PdV[i] @ PdV[j]) + Py @ dV[i] @ P @ dV[j] @ Py
        if self.theta == 0.0:
            # subject variance on the boundary: it is held at zero (as lmer's singular fit)
            self.A = np.array([[0.0, 0.0], [0.0, 1.0 / info[1, 1]]])
        else:
            self.A = np.linalg.pinv(info)

    def _df(self, l):
        v = float(l @ self.cov_beta @ l)
        g = np.array([float(l @ d @ l) for d in self.dC])
        den = float(g @ self.A @ g)
        return v, (2 * v * v / den if den > 0 else np.inf)

    def contrast(self, l):
        """(estimate, SE, Satterthwaite df, t, two-sided p) of the contrast l'b."""
        l = np.asarray(l, float)
        est = float(l @ self.beta)
        v, df = self._df(l)
        se = math.sqrt(v)
        t = est / se if se > 0 else np.nan
        return est, se, df, t, float(2 * stats.t.sf(abs(t), df))

    def f_test(self, L):
        """(F, numerator df, Satterthwaite denominator df, p) for H0: L b = 0 (rows of L independent)."""
        L = np.atleast_2d(np.asarray(L, float))
        q = L.shape[0]
        Lb = L @ self.beta
        M = L @ self.cov_beta @ L.T
        d, P = np.linalg.eigh(M)
        if np.any(d <= 0):
            raise MixedError("the hypothesis cannot be tested (contrasts not estimable)")
        t2 = (P.T @ Lb) ** 2 / d
        F = float(t2.sum() / q)
        nus = np.array([self._df(P[:, m] @ L)[1] for m in range(q)])
        if q == 1:
            ddf = nus[0]
        elif np.all(np.abs(np.diff(nus)) < 1e-8):
            ddf = float(nus.mean())
        elif np.any(nus <= 2):
            ddf = 2.0
        else:
            E = float((nus / (nus - 2)).sum())
            ddf = 2 * E / (E - q)
        return F, q, float(ddf), float(stats.f.sf(F, q, ddf))


def sum_coding(levels_index, k):
    """Sum-to-zero (deviation) coding columns of a factor with k levels: k-1 columns."""
    idx = np.asarray(levels_index)
    M = np.zeros((len(idx), k - 1))
    for j in range(k - 1):
        M[idx == j, j] = 1.0
    M[idx == k - 1, :] = -1.0
    return M


def one_way(values, groups, subjects, k):
    """Mixed model for one factor measured within subjects (``groups``: 0..k-1), cell-means coding.

    The F test uses the contrasts of R's lmerTest anova() for a single factor: the sequential (Doolittle)
    contrasts of the treatment-coded effects in the actual design.  Returns (fit, (F, df1, df2, p))."""
    groups = np.asarray(groups)
    X = np.zeros((len(values), k))
    X[np.arange(len(values)), groups] = 1.0
    fit = MixedFit(values, X, subjects)
    Xt = np.column_stack([np.ones(len(groups))] + [(groups == j).astype(float) for j in range(1, k)])
    R = np.linalg.cholesky(Xt.T @ Xt).T                 # upper: X'X = R'R
    U = R / np.diag(R)[:, None]                          # Doolittle rows, unit diagonal
    T = np.zeros((k, k))                                 # treatment coefficients from the cell means
    T[0, 0] = 1.0
    for j in range(1, k):
        T[j, j], T[j, 0] = 1.0, -1.0
    return fit, fit.f_test(U[1:] @ T)


def two_way(values, a, b, subjects, na, nb):
    """Mixed model for a between-subject factor ``a`` (0..na-1) and a within-subject factor ``b``
    (0..nb-1), with their interaction; cell-means coding (every combination needs values).

    Type III tests with the contrasts of R's lmerTest anova(): differences of the equally weighted marginal
    means from the first level, and the treatment-coded interaction.
    Returns (fit, {"a": test, "b": test, "ab": test}) with each test (F, df1, df2, p)."""
    a, b = np.asarray(a), np.asarray(b)
    X = np.zeros((len(values), na * nb))
    X[np.arange(len(values)), a * nb + b] = 1.0
    fit = MixedFit(values, X, subjects)

    def cell(i, j):
        e = np.zeros(na * nb)
        e[i * nb + j] = 1.0
        return e
    La = [sum(cell(i, j) - cell(0, j) for j in range(nb)) / nb for i in range(1, na)]
    Lb = [sum(cell(i, j) - cell(i, 0) for i in range(na)) / na for j in range(1, nb)]
    Lab = [cell(i, j) - cell(i, 0) - cell(0, j) + cell(0, 0) for i in range(1, na) for j in range(1, nb)]
    return fit, {"a": fit.f_test(np.array(La)), "b": fit.f_test(np.array(Lb)), "ab": fit.f_test(np.array(Lab))}
