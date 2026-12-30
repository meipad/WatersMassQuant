"""
Chromatographic peak integration engine for Waters TQD / LC-MS traces.

Supports:
- Auto peak detection within an RT search window (with optional Savitzky-Golay smoothing)
- Fixed time-window trapezoidal integration (exact match with MassLynx/script baseline-off mode)
- Optional linear baseline subtraction between peak start and end
- Per-sample manual boundary override
"""
from __future__ import annotations

from dataclasses import dataclass
from typing import Optional, Tuple

import numpy as np


def _gaussian_filter1d_np(y: np.ndarray, sigma: float) -> np.ndarray:
    """Pure-NumPy 1D Gaussian filter with nearest-edge padding (matches scipy mode='nearest')."""
    if sigma <= 0 or y.size < 3:
        return y.astype(np.float64, copy=True)
    radius = max(int(round(4.0 * sigma)), 1)
    x = np.arange(-radius, radius + 1, dtype=np.float64)
    kernel = np.exp(-0.5 * (x / sigma) ** 2)
    kernel /= np.sum(kernel)
    padded = np.pad(y.astype(np.float64), pad_width=radius, mode="edge")
    return np.convolve(padded, kernel, mode="valid")


def _savgol_filter_np(y: np.ndarray, window: int, polyorder: int = 2) -> np.ndarray:
    """Pure-NumPy 1D Savitzky-Golay smoothing filter with edge-value padding."""
    half = window // 2
    x = np.arange(-half, half + 1, dtype=np.float64)
    order = min(polyorder, window - 1)
    # Vandermonde design matrix -> row 0 of pinv gives smoothing kernel at center
    A = np.vander(x, N=order + 1, increasing=True)
    pinv = np.linalg.pinv(A)
    kernel = pinv[0][::-1]  # reversed for np.convolve
    padded = np.pad(y.astype(np.float64), pad_width=half, mode="edge")
    return np.convolve(padded, kernel, mode="valid")


@dataclass
class IntegrationParams:
    """Integration parameters configured per channel."""
    mode: str = "auto_peak"          # "auto_peak" or "fixed_window"
    rt_start: float = 0.0            # Search window start (auto) or integration start (fixed), min
    rt_end: float = 10.0             # Search window end (auto) or integration end (fixed), min
    smooth_method: str = "none"      # "none", "savgol", "gaussian"
    smooth_window: int = 0           # For savgol: odd >=5 (5,7,9,11,15); for gaussian: sigma*10 (e.g. 12 -> 1.2)
    subtract_baseline: bool = True   # True = subtract linear baseline between start & end
    area_unit: str = "min"           # "min" (intensity * min, Waters/Excel convention) or "sec"
    min_peak_height: float = 0.0     # Optional minimum apex height filter for auto_peak


@dataclass
class PeakResult:
    """Integration outcome for one sample and one channel."""
    area: float = 0.0
    height: float = 0.0
    apex_rt: float = 0.0
    start_rt: float = 0.0
    end_rt: float = 0.0
    baseline_start: float = 0.0
    baseline_end: float = 0.0
    n_points: int = 0
    is_manual: bool = False
    found: bool = False


def apply_smoothing(y: np.ndarray, params: IntegrationParams) -> np.ndarray:
    """Return smoothed intensity trace according to params (non-negative clamped)."""
    if y.size < 5:
        return y.astype(np.float64, copy=True)

    method = params.smooth_method
    val = params.smooth_window
    # Backward compatibility: if smooth_method=='none' but smooth_window>=5 was passed directly
    if method == "none" and val >= 5:
        method = "savgol"

    if method == "savgol" and val >= 5:
        w = int(val)
        if w % 2 == 0:
            w += 1
        w = min(w, y.size if y.size % 2 == 1 else y.size - 1)
        if w < 5:
            return y.astype(np.float64, copy=True)
        poly = min(2, w - 2)
        try:
            sm = _savgol_filter_np(y, window=w, polyorder=poly)
            return np.maximum(sm, 0.0)
        except Exception:
            return y.astype(np.float64, copy=True)

    if method == "gaussian" and val > 0:
        sigma = float(val) / 10.0
        sm = _gaussian_filter1d_np(y, sigma=sigma)
        return np.maximum(sm, 0.0)

    return y.astype(np.float64, copy=True)


def smooth_label(params: IntegrationParams, lang: str = "zh") -> str:
    """Human-readable smoothing description in zh or en."""
    method = params.smooth_method
    val = params.smooth_window
    if method == "none" and val >= 5:
        method = "savgol"
    if method == "savgol" and val >= 5:
        return f"SG平滑({val}点)" if lang == "zh" else f"SG ({val} pts)"
    if method == "gaussian" and val > 0:
        return f"高斯平滑(σ={val/10.0:.1f})" if lang == "zh" else f"Gaussian (σ={val/10.0:.1f})"
    return "未平滑" if lang == "zh" else "None"


def _trapz(y: np.ndarray, x: np.ndarray) -> float:
    if hasattr(np, "trapezoid"):
        return float(np.trapezoid(y, x))
    return float(np.trapz(y, x))


def _integrate_slice(
    t: np.ndarray,
    y_raw: np.ndarray,
    i0: int,
    i1: int,
    subtract_baseline: bool,
    area_unit: str,
    is_manual: bool = False,
) -> PeakResult:
    if i1 <= i0 or i0 < 0 or i1 >= t.size:
        return PeakResult(is_manual=is_manual, found=False)

    ts = t[i0 : i1 + 1]
    ys = y_raw[i0 : i1 + 1]
    if ts.size < 2:
        return PeakResult(is_manual=is_manual, found=False)

    apex_rel = int(np.argmax(ys))
    apex_rt = float(ts[apex_rel])
    y_start = float(ys[0])
    y_end = float(ys[-1])

    if subtract_baseline:
        dt_total = float(ts[-1] - ts[0])
        if dt_total > 0:
            bl = y_start + (y_end - y_start) * ((ts - ts[0]) / dt_total)
        else:
            bl = np.full_like(ys, min(y_start, y_end))
        y_corr = np.maximum(ys - bl, 0.0)
        area = _trapz(y_corr, ts)
        height = float(max(ys[apex_rel] - bl[apex_rel], 0.0))
        b0, b1 = y_start, y_end
    else:
        area = _trapz(np.maximum(ys, 0.0), ts)
        height = float(ys[apex_rel])
        b0, b1 = 0.0, 0.0

    if area_unit == "sec":
        area *= 60.0

    return PeakResult(
        area=area,
        height=height,
        apex_rt=apex_rt,
        start_rt=float(ts[0]),
        end_rt=float(ts[-1]),
        baseline_start=b0,
        baseline_end=b1,
        n_points=int(ts.size),
        is_manual=is_manual,
        found=True,
    )


def _find_auto_peak_bounds(
    t: np.ndarray,
    y_raw: np.ndarray,
    w0: int,
    w1: int,
) -> Tuple[int, int]:
    """
    Robust chromatographic peak boundary finder inside [w0, w1].

    Uses Gaussian envelope smoothing (resistant to electrospray / TQD shot-noise
    jitter near the apex) to find the true peak start and end valleys/baseline,
    then snaps each boundary within +/-2 points to the local minimum on the
    lightly smoothed trace.
    """
    sub = y_raw[w0 : w1 + 1]
    n = sub.size
    if n < 5:
        return w0, w1

    # Estimate sampling rate to choose a scale-consistent Gaussian sigma (~0.015 min, clamped 1.5..4.0 pts)
    dt = float(np.median(np.diff(t[w0 : w1 + 1])))
    sigma = min(max(0.015 / max(dt, 1e-6), 1.5), 4.0)
    env = _gaussian_filter1d_np(sub, sigma=sigma)

    apex_rel = int(np.argmax(env))
    apex_val = float(env[apex_rel])
    floor = float(np.percentile(sub, 5))
    prom = max(apex_val - floor, 1e-12)
    if prom <= 0 or apex_val <= 0:
        return w0, w1

    # Stop thresholds relative to peak prominence
    base_level = floor + prom * 0.015      # 1.5% of peak height -> reached baseline
    low_slope_zone = floor + prom * 0.08   # below 8% height, stop if slope flattens/reverses

    # Walk left on smooth envelope
    left = apex_rel
    while left > 0:
        cur = env[left]
        if cur <= base_level:
            break
        # Check if we hit a genuine valley (next 2 points rise)
        if env[left - 1] > cur:
            # Allow valley stop if below 35% of height, OR if there is a major adjacent peak rising >12% prominence
            look_ahead_max = float(np.max(env[max(0, left - 6) : left]))
            if cur <= floor + prom * 0.35 or (look_ahead_max - cur) > prom * 0.12:
                break
        # Flat tail check in low zone
        if cur <= low_slope_zone and left >= 2:
            drop_2 = env[left] - env[left - 2]
            if drop_2 <= prom * 0.004:
                break
        left -= 1

    # Walk right on smooth envelope
    right = apex_rel
    while right < n - 1:
        cur = env[right]
        if cur <= base_level:
            break
        if env[right + 1] > cur:
            look_ahead_max = float(np.max(env[right + 1 : min(n, right + 7)]))
            if cur <= floor + prom * 0.35 or (look_ahead_max - cur) > prom * 0.12:
                break
        if cur <= low_slope_zone and right <= n - 3:
            drop_2 = env[right] - env[right + 2]
            if drop_2 <= prom * 0.004:
                break
        right += 1

    # Snap boundaries within +-2 points on raw trace to local minimum so baseline anchors cleanly
    l_lo, l_hi = max(0, left - 2), min(apex_rel, left + 2)
    if l_hi > l_lo:
        left = l_lo + int(np.argmin(sub[l_lo : l_hi + 1]))
    r_lo, r_hi = max(apex_rel, right - 2), min(n - 1, right + 2)
    if r_hi > r_lo:
        right = r_lo + int(np.argmin(sub[r_lo : r_hi + 1]))

    if right - left < 2:
        left = max(0, apex_rel - 1)
        right = min(n - 1, apex_rel + 1)
    return w0 + left, w0 + right


def integrate_chromatogram(
    times: np.ndarray,
    intensities: np.ndarray,
    params: IntegrationParams,
    manual_bounds: Optional[Tuple[float, float]] = None,
) -> PeakResult:
    """Integrate a chromatographic trace with optional manual boundary override."""
    if times.size < 2 or intensities.size < 2:
        return PeakResult(found=False)

    # Ensure strictly ascending time order
    if times.size > 1 and times[0] > times[-1]:
        order = np.argsort(times)
        t = times[order]
        y_raw = intensities[order]
    else:
        t = times
        y_raw = intensities

    if manual_bounds is not None:
        rt_lo, rt_hi = sorted(manual_bounds)
        mask = (t >= rt_lo) & (t <= rt_hi)
        idxs = np.where(mask)[0]
        if idxs.size < 2:
            # Snap to nearest indices
            i0 = int(np.argmin(np.abs(t - rt_lo)))
            i1 = int(np.argmin(np.abs(t - rt_hi)))
            if i1 <= i0:
                return PeakResult(is_manual=True, found=False)
        else:
            i0, i1 = int(idxs[0]), int(idxs[-1])
        y_eval = apply_smoothing(y_raw, params)
        return _integrate_slice(
            t, y_eval, i0, i1,
            subtract_baseline=params.subtract_baseline,
            area_unit=params.area_unit,
            is_manual=True,
        )

    rt_lo = min(params.rt_start, params.rt_end)
    rt_hi = max(params.rt_start, params.rt_end)
    mask = (t >= rt_lo) & (t <= rt_hi)
    idxs = np.where(mask)[0]
    if idxs.size < 2:
        return PeakResult(found=False)
    w0, w1 = int(idxs[0]), int(idxs[-1])

    y_eval = apply_smoothing(y_raw, params)

    if params.mode == "fixed_window":
        return _integrate_slice(
            t, y_eval, w0, w1,
            subtract_baseline=params.subtract_baseline,
            area_unit=params.area_unit,
            is_manual=False,
        )

    # auto_peak mode: Gaussian envelope valley finding on y_eval,
    # integrating on y_eval so visual curve & integrated area match 100%
    i0, i1 = _find_auto_peak_bounds(t, y_eval, w0, w1)
    res = _integrate_slice(
        t, y_eval, i0, i1,
        subtract_baseline=params.subtract_baseline,
        area_unit=params.area_unit,
        is_manual=False,
    )
    if params.min_peak_height > 0 and res.height < params.min_peak_height:
        return PeakResult(found=False)
    return res


def suggest_rt_window(times: np.ndarray, intensities: np.ndarray) -> Tuple[float, float, float]:
    """
    Estimate a reasonable default search window (rt_start, rt_end, apex_rt)
    from a representative chromatogram trace.
    """
    if times.size < 5 or intensities.size < 5:
        return 0.0, 5.0, 0.0
    t_min, t_max = float(times[0]), float(times[-1])
    apex_idx = int(np.argmax(intensities))
    apex_rt = float(times[apex_idx])
    apex_val = float(intensities[apex_idx])
    if apex_val <= 0:
        return round(t_min, 3), round(t_max, 3), 0.0

    # Estimate FWHM to set a comfortable search window (~4x FWHM, clamped to [0.15, 0.60] min)
    half = apex_val * 0.5
    li = apex_idx
    while li > 0 and intensities[li] > half:
        li -= 1
    ri = apex_idx
    while ri < times.size - 1 and intensities[ri] > half:
        ri += 1
    fwhm = max(float(times[ri] - times[li]), 0.04)
    pad = min(max(fwhm * 3.0, 0.12), 0.50)
    rt_s = max(t_min, apex_rt - pad)
    rt_e = min(t_max, apex_rt + pad)
    return round(rt_s, 3), round(rt_e, 3), round(apex_rt, 3)
