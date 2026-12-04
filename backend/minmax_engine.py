"""
Motor de Cálculo: Mínimo, Máximo y Stock de Seguridad
ATI-PA-INV-003 v3.0 — rev03.08.26

Port 1:1 de frontend/src/minMaxCalculator.ts + minMaxConfig.ts, para que el
"Sugerido" de /api/purchase-suggestion use la misma "regla máxima" que el
motor Min/Max del frontend (hoy solo usado ahí para enriquecer el Excel).
"""
import math

SERVICE_LEVEL_MATRIX = {
    'A': {'X': 0.98, 'Y': 0.96, 'Z': 0.94},
    'B': {'X': 0.95, 'Y': 0.93, 'Z': 0.90},
    'C': {'X': 0.91, 'Y': 0.88, 'Z': 0.84},
    'D': {'X': None, 'Y': None, 'Z': None},
    'E': {'X': None, 'Y': None, 'Z': None},
}

PEAK_COEFF = {'X': 1.0, 'Y': 0.5, 'Z': 0.2}
CV_LIMIT_CLASS_X = 0.5
FRACTIONAL_CODE_PREFIXES = ['28']
SELLOUT_WEIGHTS = [12 - i for i in range(12)]


def service_level_aux(abc):
    row = SERVICE_LEVEL_MATRIX.get(abc) or {}
    x = row.get('X')
    return x if x is not None else 0.91


def _mean(vals):
    return (sum(vals) / len(vals)) if vals else 0.0


def _stdev(vals):
    """Desviación estándar muestral (DESVEST.S)."""
    n = len(vals)
    if n < 2:
        return 0.0
    m = _mean(vals)
    sq = sum((v - m) ** 2 for v in vals)
    return math.sqrt(sq / (n - 1))


def normal_inv_std(p):
    """Aproximación racional de Peter Acklam. Equivalente a DISTR.NORM.ESTAND.INV."""
    if p <= 0:
        return float('-inf')
    if p >= 1:
        return float('inf')
    if p == 0.5:
        return 0.0

    a = [-3.969683028665376e1, 2.209460984245205e2, -2.759285104469687e2,
         1.383577518672690e2, -3.066479806614716e1, 2.506628277459239e0]
    b = [-5.447609879822406e1, 1.615858368580409e2, -1.556989798598866e2,
         6.680131188771972e1, -1.328068155288572e1]
    c = [-7.784894002430293e-3, -3.223964580411365e-1, -2.400758277161838e0,
         -2.549732539343734e0, 4.374664141464968e0, 2.938163982698783e0]
    d = [7.784695709041462e-3, 3.224671290700398e-1, 2.445134137142996e0,
         3.754408661907416e0]

    p_low = 0.02425
    p_high = 1 - p_low

    if p < p_low:
        q = math.sqrt(-2 * math.log(p))
        return (((((c[0] * q + c[1]) * q + c[2]) * q + c[3]) * q + c[4]) * q + c[5]) / \
               ((((d[0] * q + d[1]) * q + d[2]) * q + d[3]) * q + 1)
    if p <= p_high:
        q = p - 0.5
        r = q * q
        return (((((a[0] * r + a[1]) * r + a[2]) * r + a[3]) * r + a[4]) * r + a[5]) * q / \
               (((((b[0] * r + b[1]) * r + b[2]) * r + b[3]) * r + b[4]) * r + 1)
    q = math.sqrt(-2 * math.log(1 - p))
    return -(((((c[0] * q + c[1]) * q + c[2]) * q + c[3]) * q + c[4]) * q + c[5]) / \
            ((((d[0] * q + d[1]) * q + d[2]) * q + d[3]) * q + 1)


def normal_inv(p, mu, sigma):
    return mu + sigma * normal_inv_std(p)


def normal_conf_interval(alpha, sigma, n):
    if n <= 0 or sigma <= 0 or alpha <= 0 or alpha >= 1:
        return 0.0
    z = abs(normal_inv_std(alpha / 2))
    return z * sigma / math.sqrt(n)


def round_min_max(value, default_code='', mode='min'):
    """Numeral 5.4: prefijo fraccionado -> 2 decimales; resto -> entero
    (ceil para mínimo, round para máximo)."""
    if value <= 0:
        return 0.0
    is_fractional = any((default_code or '').startswith(pfx) for pfx in FRACTIONAL_CODE_PREFIXES)
    if is_fractional:
        return round(value * 100) / 100
    return float(math.ceil(value)) if mode == 'min' else float(round(value))


def _calc_base(sales, abc, xyz, default_code):
    n = len(sales)
    if n == 0:
        return None
    service_level = (SERVICE_LEVEL_MATRIX.get(abc) or {}).get(xyz)
    if service_level is None:
        return None  # clase D/E — no aplica

    avg_sales = _mean(sales)
    std_sales = _stdev(sales)
    coeff = PEAK_COEFF.get(xyz, PEAK_COEFF['Z'])
    peak_threshold = avg_sales + std_sales * coeff

    flattened = [avg_sales if v > peak_threshold else v for v in sales]

    weights = SELLOUT_WEIGHTS
    total_weight = sum(weights)
    sell_out = sum(flattened[i] * weights[i] for i in range(min(n, len(weights)))) / total_weight

    std_dev = _stdev(flattened)
    n_months = len([v for v in sales if v > 0]) or n
    alpha = 1 - service_level
    ci = normal_conf_interval(alpha, std_dev, n_months)

    min_raw = sell_out + ci
    min_v = round_min_max(min_raw, default_code, 'min')

    max_raw_unguarded = 0.0 if min_raw <= 0 else normal_inv(service_level, min_raw, std_dev)
    max_raw = max(max_raw_unguarded, min_raw)
    max_v = round_min_max(max_raw, default_code, 'max')

    ss_raw = normal_inv_std(service_level) * std_dev
    safety_raw = min_raw if (ss_raw <= 0 and min_raw > 0) else ss_raw
    safety = round_min_max(safety_raw, default_code, 'min')

    return {
        'sell_out': sell_out, 'std_dev': std_dev, 'ci': ci,
        'min': min_v, 'max': max_v, 'safety_stock': safety,
        'min_raw': min_raw, 'max_raw': max_raw, 'safety_raw': safety_raw,
        'peak_threshold': peak_threshold, 'flattened': flattened,
        'service_level': service_level,
    }


def _calc_cv_adjusted(sales, abc, xyz, base, default_code):
    if xyz == 'X':
        return None
    n = len(sales)
    service_level_aux_v = service_level_aux(abc)

    avg_real = _mean(sales)
    std_real = _stdev(sales)
    cv_real = (std_real / avg_real) if avg_real > 0 else 0.0
    cv_adjust_factor = min(1.0, CV_LIMIT_CLASS_X / cv_real) if cv_real > 0 else 1.0

    std_dev_adj = base['std_dev'] * cv_adjust_factor
    n_months = len([v for v in sales if v > 0]) or n
    alpha = 1 - service_level_aux_v
    ci = normal_conf_interval(alpha, std_dev_adj, n_months)

    min_raw = base['sell_out'] + ci
    min_v = round_min_max(min_raw, default_code, 'min')

    max_raw_unguarded = 0.0 if min_raw <= 0 else normal_inv(service_level_aux_v, min_raw, std_dev_adj)
    max_raw = max(max_raw_unguarded, min_raw)
    max_v = round_min_max(max_raw, default_code, 'max')

    ss_raw = normal_inv_std(service_level_aux_v) * std_dev_adj
    safety_raw = min_raw if (ss_raw <= 0 and min_raw > 0) else ss_raw
    safety = round_min_max(safety_raw, default_code, 'min')

    return {
        **base,
        'ci': ci, 'min': min_v, 'max': max_v, 'safety_stock': safety,
        'min_raw': min_raw, 'max_raw': max_raw, 'safety_raw': safety_raw,
        'service_level': service_level_aux_v,
        'cv_real': cv_real, 'cv_adjust_factor': cv_adjust_factor, 'std_dev_adj': std_dev_adj,
    }


def _calc_demand_adjusted(sales, abc, xyz, base, default_code):
    if xyz == 'X':
        return None
    n = len(sales)
    service_level_aux_v = service_level_aux(abc)

    avg_real = _mean(sales)
    std_real = _stdev(sales)
    cv_real = (std_real / avg_real) if avg_real > 0 else 0.0
    cv_adjust_factor = min(1.0, CV_LIMIT_CLASS_X / cv_real) if cv_real > 0 else 1.0

    peak_threshold_adj = avg_real + std_real * cv_adjust_factor
    peak_count = len([v for v in sales if v > peak_threshold_adj])

    non_peak_months = [v for v in sales if v > 0 and v <= base['peak_threshold']]
    avg_without_peaks = _mean(non_peak_months) if non_peak_months else avg_real

    new_flattened = []
    for v in sales:
        if v > peak_threshold_adj:
            if xyz in ('Y', 'Z') and peak_count <= 3:
                new_flattened.append(avg_without_peaks)
            else:
                new_flattened.append(avg_real)
        else:
            new_flattened.append(v)

    non_zero_adj = [v for v in new_flattened if v > 0]
    sell_out_sin_pico = _mean(non_zero_adj) if non_zero_adj else 0.0

    weights = SELLOUT_WEIGHTS
    total_weight = sum(weights)
    sell_out = sum(new_flattened[i] * weights[i] for i in range(min(n, len(weights)))) / total_weight

    std_dev = _stdev(new_flattened)
    n_months = len([v for v in new_flattened if v > 0]) or n
    alpha = 1 - service_level_aux_v
    ci = normal_conf_interval(alpha, std_dev, n_months)

    min_raw = sell_out + ci
    min_v = round_min_max(min_raw, default_code, 'min')

    max_raw_unguarded = 0.0 if min_raw <= 0 else normal_inv(service_level_aux_v, min_raw, std_dev)
    max_raw = max(max_raw_unguarded, min_raw)
    max_v = round_min_max(max_raw, default_code, 'max')

    ss_raw = normal_inv_std(service_level_aux_v) * std_dev
    safety_raw = min_raw if (ss_raw <= 0 and min_raw > 0) else ss_raw
    safety = round_min_max(safety_raw, default_code, 'min')

    return {
        'sell_out': sell_out, 'std_dev': std_dev, 'ci': ci,
        'min': min_v, 'max': max_v, 'safety_stock': safety,
        'min_raw': min_raw, 'max_raw': max_raw, 'safety_raw': safety_raw,
        'peak_threshold': peak_threshold_adj, 'flattened': new_flattened,
        'service_level': service_level_aux_v,
        'sell_out_sin_pico': sell_out_sin_pico, 'avg_without_peaks': avg_without_peaks,
        'peak_count': peak_count, 'cv_adjust_factor': cv_adjust_factor,
    }


def calculate_min_max(monthly_sales, abc_class, xyz_class, default_code=''):
    """Calcula las 3 capas (base, cv_adjusted, demand_adjusted) y la capa de
    referencia (demand_adjusted para Y/Z, base para X). monthly_sales: 12
    valores, índice 0 = mes más reciente (se rellena/trunca a 12)."""
    abc = (abc_class or 'C').upper()
    xyz = (xyz_class or 'X').upper()
    sales = [float(monthly_sales[i]) if i < len(monthly_sales) else 0.0 for i in range(12)]

    is_yz = xyz in ('Y', 'Z')

    base = _calc_base(sales, abc, xyz, default_code)
    if base is None:
        return {'base': None, 'cv_adjusted': None, 'demand_adjusted': None,
                'reference': None, 'is_yz': is_yz}

    cv_adjusted = _calc_cv_adjusted(sales, abc, xyz, base, default_code) if is_yz else None
    demand_adjusted = _calc_demand_adjusted(sales, abc, xyz, base, default_code) if is_yz else None

    reference = (demand_adjusted or base) if is_yz else base

    return {
        'base': base, 'cv_adjusted': cv_adjusted, 'demand_adjusted': demand_adjusted,
        'reference': reference, 'is_yz': is_yz,
    }
