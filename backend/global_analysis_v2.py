"""
🧠 ANÁLISIS GLOBAL IA V2.2 (ROBUSTO)
Lógica de Dos Fases: Rescate (Urgente) vs Normalization (Salud).
"""

import math


def _transfer_city(name):
    """Ciudad de la sala/almacén. Solo se traspasa entre la MISMA ciudad."""
    n = (name or "").upper()
    if any(t in n for t in ("VELARDE", "VENTURA", "BENI", "EQUIPETROL", "SANTA CRUZ", "SCZ", "HAMACAS")):
        return "SCZ"
    if any(t in n for t in ("SAN MARTIN", "AMERICA", "CBBA", "COCHABAMBA")):
        return "CBBA"
    return "LP"  # La Paz: ANDYS, NUBA La Paz, almacenes LP, Sucre


def _transfer_empresa(name):
    """Empresa de la sala: ANDYS, EXP (Expandia) o ATI (NUBA Andy's)."""
    n = (name or "").upper()
    if "EXPANDIA" in n:
        return "EXP"
    if "ANDYS" in n or "YAM YAM" in n:
        return "ANDYS"
    return "ATI"


def _is_almacen(name):
    return "ALMACEN" in (name or "").upper()


def _can_transfer(src_name, dest_name):
    """Regla de traspaso permitido:
      - Debe ser la MISMA ciudad.
      - El almacén es infra regional: surte a cualquier empresa de su ciudad.
      - Sala→sala: solo entre la MISMA empresa (ATI↔ATI, EXP↔EXP, ANDYS↔ANDYS)."""
    if _transfer_city(src_name) != _transfer_city(dest_name):
        return False
    if _is_almacen(src_name):
        return True
    return _transfer_empresa(src_name) == _transfer_empresa(dest_name)


def analyze_global_to_my_warehouse(products_list, warehouses, dest_warehouse_id):
    """
    Analiza la red para abastecer una sucursal destino fija con lógica de dos fases.
    """
    
    # 0. CONFIGURACIÓN y CONSTANTES
    TARGET_DAYS_RESCUE = 7
    TARGET_DAYS_NORM = 15
    
    # Ventanas base
    WINDOW_PENDING_RESCUE_BASE = 7
    WINDOW_PENDING_NORM_BASE = 21

    FLOOR_DAYS_SRC_RESCUE = 15
    FLOOR_DAYS_SRC_NORM = 45

    dest_id = str(dest_warehouse_id)
    warehouse_ids = [str(w['id']) for w in warehouses if w.get('id') is not None]
    warehouse_names = {str(w['id']): w['name'] for w in warehouses}
    num_wh = max(1, len(warehouse_ids))
    
    products_analysis = []

    for product in products_list:
        pid = str(product.get('id'))
        p_name = product.get('name', 'N/A')
        
        stock_by_wh = product.get('stock_by_wh', {})
        sales_by_wh = product.get('sales_by_wh', {})
        pending_by_wh = product.get('pending_by_wh', {})
        abc_dest = product.get('abc_by_wh', {}).get(dest_id, {}).get('category', 'E')
        
        # 1. ANÁLISIS DE DEMANDA DESTINO
        sales_30d_dest = float(sales_by_wh.get(dest_id, 0))
        v_hist = sales_30d_dest / 30.0

        v_dest = v_hist

        if v_dest <= 0:
            sales_30d_global = sum(float(v or 0) for v in sales_by_wh.values())
            v_dest = max(0.01, (sales_30d_global / num_wh) / 30.0)

        stock_dest = float(stock_by_wh.get(dest_id, 0))
        if v_dest <= 0.01 and stock_dest <= 0:
            continue

        # 2. DEFINICIÓN DE FASE Y VENTANAS DINÁMICAS
        window_rescue = WINDOW_PENDING_RESCUE_BASE
        window_norm = WINDOW_PENDING_NORM_BASE

        # Tránsito = traspasos ya en camino a la sala: cuenta COMPLETO (stock que va a llegar),
        # si no, el motor re-manda a una sala ya abastecida y dispara la cobertura.
        transit_dest = float((product.get('transit_in_by_wh', {}) or {}).get(dest_id, 0))
        pending_dest_rescue = min(float(pending_by_wh.get(dest_id, 0)), v_dest * window_rescue)
        stock_eff_rescue = stock_dest + transit_dest + pending_dest_rescue
        cov_days_rescue = stock_eff_rescue / v_dest if v_dest > 0 else 999

        phase = 'NORMALIZACIÓN'
        target_days = TARGET_DAYS_NORM
        floor_src = FLOOR_DAYS_SRC_NORM
        
        if cov_days_rescue < TARGET_DAYS_RESCUE:
            phase = 'RESCATE'
            target_days = 3 if abc_dest == 'AA' else TARGET_DAYS_RESCUE
            floor_src = FLOOR_DAYS_SRC_RESCUE
        
        # 3. CÁLCULO DE NECESIDAD
        current_window = window_rescue if phase == 'RESCATE' else window_norm
        pending_dest_final = min(float(pending_by_wh.get(dest_id, 0)), v_dest * current_window)
        stock_eff_dest = stock_dest + transit_dest + pending_dest_final
        
        target_stock = v_dest * target_days
        need_units = max(0, target_stock - stock_eff_dest)
        
        if need_units < 1: 
            continue

        # 4. BÚSQUEDA DE DONANTES
        candidates = []
        dest_name_g = warehouse_names.get(dest_id, "")
        # REGLA: sala→sala solo si NINGÚN almacén (misma ciudad) tiene stock. Si un almacén
        # puede surtir, la sala se abastece de él y las salas NO donan.
        almacen_has_stock_g = any(
            _is_almacen(warehouse_names.get(sid, "")) and sid != dest_id
            and _can_transfer(warehouse_names.get(sid, ""), dest_name_g)
            and float(stock_by_wh.get(sid, 0)) > 0
            for sid in warehouse_ids
        )
        for src_id in warehouse_ids:
            if src_id == dest_id: continue
            src_name_g = warehouse_names.get(src_id, "")
            if not _can_transfer(src_name_g, dest_name_g): continue  # misma ciudad + empresa
            # Almacén con stock disponible → las salas no donan (solo el almacén surte).
            if almacen_has_stock_g and not _is_almacen(src_name_g): continue
            src_stock = float(stock_by_wh.get(src_id, 0))
            if src_stock <= 0: continue

            src_sales_30d = float(sales_by_wh.get(src_id, 0))
            v_src = max(0.01, src_sales_30d / 30.0)
            
            src_floor_stock = floor_src * v_src
            safety_floor = min(5, src_stock * 0.5) 
            final_reserved = max(src_floor_stock, safety_floor, src_stock * 0.1)
            
            src_surplus = max(0, src_stock - final_reserved)
            if src_surplus < 1: continue
            
            qty_transfer = math.floor(min(need_units, src_surplus))
            if qty_transfer < 1: continue
            
            src_post_stock = src_stock - qty_transfer
            src_post_cov = src_post_stock / v_src
            
            dest_post_stock = stock_dest + qty_transfer
            dest_post_cov = dest_post_stock / v_dest if v_dest > 0 else 999
            
            # 6. SCORING INTELIGENTE
            benefit_score = 0
            if phase == 'RESCATE':
                debt = max(0, (v_dest * TARGET_DAYS_RESCUE) - stock_eff_rescue)
                benefit_score = 50 + (min(debt, qty_transfer) / max(debt, 1) * 50)
            else:
                benefit_score = (qty_transfer / need_units) * 60
                
            risk_penalty = max(0, (5 - (src_post_cov - floor_src)) * 5) if (src_post_cov - floor_src) < 5 else 0
            
            final_score = benefit_score - risk_penalty

            # 8. CÁLCULO DE CANTIDAD BASE (Sin ML) para comparación
            v_hist_calc = max(0.01, (sales_30d_dest / 30.0))
            if v_hist_calc <= 0.01:
                sales_30d_global_all = sum(float(v or 0) for v in sales_by_wh.values())
                v_hist_calc = max(0.01, (sales_30d_global_all / num_wh) / 30.0)
            
            # Simple need calculation (Formula)
            pending_hist = min(float(pending_by_wh.get(dest_id, 0)), v_hist_calc * (7 if phase == 'RESCATE' else 21))
            need_hist = max(0, v_hist_calc * target_days - (stock_dest + pending_hist))
            qty_formula = math.floor(min(need_hist, src_surplus))

            # 8. GENERAR EXPLICACIÓN
            reason = f"Fase {phase}"
            if phase == 'RESCATE':
                reason = "Rescate Crítico: Cobertura inferior a 7 días (basado en historial)."

            candidates.append({
                "source_id": src_id,
                "source_name": warehouse_names.get(src_id, "N/A"),
                "qty": qty_transfer,
                "qty_formula": qty_formula, # Para el UI comparison
                "score": round(final_score, 1),
                "phase": phase,
                "reason": reason,
                "dest_post_coverage": dest_post_cov,
                "source_initial_coverage": src_stock / v_src,
                "source_post_coverage": src_post_cov,
                "dest_initial_coverage": stock_dest / v_dest
            })
            
        candidates.sort(key=lambda x: x['score'], reverse=True)
        if candidates:
            best_match = candidates[0]
            products_analysis.append({
                "product_id": pid,
                "product_name": p_name,
                "product_barcode": product.get('barcode', ''),
                "dest_stock": round(stock_dest),
                "dest_coverage_days": stock_dest / v_dest if v_dest > 0 else 999,
                "phase": phase,
                "stock_by_wh": stock_by_wh,
                "proposed_plan": candidates[:2],
                "top_sources": candidates[2:6],
                "best_source_name": best_match['source_name'],
                "best_qty": best_match['qty'],
                "best_qty_formula": best_match['qty_formula'],
                "score": best_match['score']
            })

    products_analysis.sort(key=lambda x: (0 if x['phase'] == 'RESCATE' else 1, -x['score']))

    return {
        "analysis_result": f"Análisis completado. {len(products_analysis)} sugerencias.",
        "products": products_analysis,
        "global_stats": {
            "total": len(products_list),
            "withSuggestions": len(products_analysis)
        }
    }


def allocate_transfers_coordinated(products_list, warehouses, dest_ids, merge_locations=None,
                                   abc_coverage=None, days=30, abc_map=None):
    """
    Asigna traspasos a VARIAS salas destino de forma COORDINADA: usa un único mapa
    de stock de donantes mutable por producto, de modo que el mismo stock nunca se
    asigna dos veces. Reutiliza las reglas de necesidad/excedente/piso del motor
    `analyze_global_to_my_warehouse` (fases RESCATE/NORMALIZACIÓN).

    Args:
        products_list: productos del cache (con stock_by_wh, sales_by_wh,
            pending_by_wh, abc_by_wh — str-keyed).
        warehouses: salas candidatas (donantes y destinos), list de {id, name}.
        dest_ids: ids (str) de las salas destino a abastecer.
        merge_locations: opcional {child_wh_id: parent_wh_id} para consolidar una
            sub-sala en su sala padre (ej. Piso3 -> San Miguel). La hija se excluye
            como donante/destino y su stock/ventas/tránsito se suman al padre.
        abc_coverage: {ABC: días} del modal de exportación. Define el OBJETIVO de
            cobertura del destino y el PISO del donante (no se le quita stock que lo
            deje por debajo de sus días ABC).
        days: ventana de ventas (30/90/180) para calcular la venta diaria.

    Returns:
        { pid(str): {
            "transfers": [ {source_id, source_name, dest_id, dest_name, qty} ],
            "incoming_by_dest": { dest_id(str): qty },       # unidades acreditadas al destino
            "pending_capped_by_dest": { dest_id(str): qty }  # OC pendiente limitada por ventana
        } }
    """
    # Umbral SOLO para clasificar fase (RESCATE vs NORMALIZACIÓN) → prioridad de atención
    # y ventana de pendientes. El OBJETIVO del destino y el PISO del donante salen de los
    # días de cobertura ABC del modal (abc_coverage), no de constantes fijas.
    TARGET_DAYS_RESCUE = 7
    WINDOW_PENDING_RESCUE = 7
    WINDOW_PENDING_NORM = 21

    abc_coverage = {str(k).upper(): float(v or 0) for k, v in (abc_coverage or {}).items()}
    days_div = float(days) if days and days > 0 else 30.0
    # ABC CONSOLIDADO por producto (mismo que usa la compra y la columna "ABC T" del grid):
    # el objetivo de cobertura del traspaso debe ser el máximo del ABC del PRODUCTO que el
    # usuario fijó, no el ABC por-sala del cache (ventana 30d) — si no, el traspaso apunta a
    # un máximo distinto al que se ve en pantalla (síntoma: cobertura del traspaso no coincide).
    abc_map = {str(k): (str(v).upper() if v else 'E') for k, v in (abc_map or {}).items()}

    def prod_cov_days(pid, fallback_abc='E'):
        """Días de cobertura del máximo ABC del producto (consolidado del rango)."""
        abc = abc_map.get(str(pid)) or (str(fallback_abc).upper() if fallback_abc else 'E')
        return abc_coverage.get(abc, 0.0)

    merge_locations = merge_locations or {}
    wh_names = {str(w['id']): w['name'] for w in warehouses if w.get('id') is not None}

    # Salas efectivas (excluyendo hijas consolidadas)
    all_wh_ids = [str(w['id']) for w in warehouses if w.get('id') is not None]
    eff_wh_ids = [w for w in all_wh_ids if w not in merge_locations]
    eff_dest_ids = [d for d in dest_ids if d not in merge_locations]

    def merged(by_wh, wh_id):
        """Valor de la sala wh_id sumando las sub-salas consolidadas en ella."""
        total = float(by_wh.get(wh_id, 0) or 0)
        for child, parent in merge_locations.items():
            if parent == wh_id:
                total += float(by_wh.get(child, 0) or 0)
        return total

    result = {}

    for product in products_list:
        pid = str(product.get('id'))
        stock_by_wh = product.get('stock_by_wh', {}) or {}
        sales_by_wh = product.get('sales_by_wh', {}) or {}
        pending_by_wh = product.get('pending_by_wh', {}) or {}
        transit_in_by_wh = product.get('transit_in_by_wh', {}) or {}
        abc_by_wh = product.get('abc_by_wh', {}) or {}

        # Stock mutable de donantes (consolidado), str-keyed
        donor_stock = {w: merged(stock_by_wh, w) for w in eff_wh_ids}

        incoming_by_dest = {}
        pending_capped_by_dest = {}
        transfers = []

        # 1. Calcular necesidad y fase por destino
        dest_info = []
        for dest_id in eff_dest_ids:
            sales_win = merged(sales_by_wh, dest_id)
            v_dest = sales_win / days_div
            if v_dest <= 0:
                # Sin ventas: no se calcula necesidad de traspaso (igual que compra da sugerido 0)
                pending_capped_by_dest[dest_id] = 0.0
                continue

            # Objetivo del destino = días del máximo ABC del PRODUCTO (consolidado, igual que
            # el pedido y el grid). No se usa el ABC por-sala del cache para no descuadrar.
            target_days = prod_cov_days(pid, product.get('abc_category'))
            if target_days <= 0:
                pending_capped_by_dest[dest_id] = 0.0
                continue

            pending_raw = merged(pending_by_wh, dest_id)
            # Tránsito = traspasos YA en camino a la sala. Es stock real que va a llegar, así que
            # cuenta COMPLETO en la posición del destino. Si no se cuenta, el motor re-manda a
            # una sala que ya tiene suficiente en camino y dispara la cobertura (ej. 157/227 días).
            transit_dest = merged(transit_in_by_wh, dest_id)
            pending_rescue = min(pending_raw, v_dest * WINDOW_PENDING_RESCUE)
            cov_days_rescue = (donor_stock[dest_id] + transit_dest + pending_rescue) / v_dest

            # La fase solo define prioridad de atención y ventana de pendientes.
            if cov_days_rescue < TARGET_DAYS_RESCUE:
                phase = 'RESCATE'
                window = WINDOW_PENDING_RESCUE
            else:
                phase = 'NORMALIZACIÓN'
                window = WINDOW_PENDING_NORM

            pending_capped = min(pending_raw, v_dest * window)
            pending_capped_by_dest[dest_id] = round(pending_capped, 2)

            dest_info.append({
                'dest_id': dest_id, 'v_dest': v_dest, 'phase': phase,
                'target_days': target_days,
                'pending_capped': pending_capped,
                'transit_in': transit_dest,
            })

        # 2. Orden: RESCATE primero, luego mayor necesidad
        # stock efectivo del destino = stock físico + pedido (capado) + tránsito en camino.
        def _need(d):
            stock_eff = donor_stock[d['dest_id']] + d['pending_capped'] + d['transit_in']
            return max(0.0, d['v_dest'] * d['target_days'] - stock_eff)
        dest_info.sort(key=lambda d: (0 if d['phase'] == 'RESCATE' else 1, -_need(d)))

        # 3. Asignar donantes coordinadamente
        for d in dest_info:
            dest_id = d['dest_id']
            v_dest = d['v_dest']
            stock_eff = donor_stock[dest_id] + d['pending_capped'] + d['transit_in']
            remaining = max(0.0, v_dest * d['target_days'] - stock_eff)
            if remaining < 1:
                continue

            # Candidatos donantes ordenados por excedente.
            # Piso del donante = sus días de cobertura ABC del modal: nunca se le quita
            # stock que lo deje por debajo de (días_ABC × venta_diaria).
            # REGLA CLAVE (negocio): la sala se abastece PRIMERO del ALMACÉN. Solo se hace
            # traspaso SALA→SALA cuando NINGÚN almacén (misma ciudad) tiene stock — o sea,
            # cuando la sala no tiene de dónde abastecerse. Si un almacén tiene stock, se surte
            # de ahí y las salas NO donan.
            almacen_candidates = []
            sala_candidates = []
            dest_name = wh_names.get(dest_id, "")
            for src_id in eff_wh_ids:
                if src_id == dest_id:
                    continue
                src_name = wh_names.get(src_id, "")
                if not _can_transfer(src_name, dest_name):
                    continue  # misma ciudad + misma empresa (almacén surte a todas)
                src_stock = donor_stock[src_id]
                if src_stock <= 0:
                    continue
                v_src = merged(sales_by_wh, src_id) / days_div
                # Piso del donante = días del máximo ABC del producto (consolidado) × su venta.
                reserved = prod_cov_days(pid, product.get('abc_category')) * v_src
                surplus = max(0.0, src_stock - reserved)
                if surplus < 1:
                    continue
                if _is_almacen(src_name):
                    almacen_candidates.append((src_id, surplus))
                else:
                    sala_candidates.append((src_id, surplus))
            # Almacén con stock → surte él; salas NO donan. Almacenes en 0 → recién sala→sala.
            candidates = almacen_candidates if almacen_candidates else sala_candidates
            candidates.sort(key=lambda x: x[1], reverse=True)

            for src_id, surplus in candidates:
                if remaining < 1:
                    break
                qty = math.floor(min(remaining, surplus, donor_stock[src_id]))
                if qty < 1:
                    continue
                donor_stock[src_id] -= qty
                donor_stock[dest_id] += qty
                remaining -= qty
                incoming_by_dest[dest_id] = incoming_by_dest.get(dest_id, 0) + qty
                transfers.append({
                    "source_id": src_id,
                    "source_name": wh_names.get(src_id, "—"),
                    "dest_id": dest_id,
                    "dest_name": wh_names.get(dest_id, "—"),
                    "qty": qty,
                })

        result[pid] = {
            "transfers": transfers,
            "incoming_by_dest": incoming_by_dest,
            "pending_capped_by_dest": pending_capped_by_dest,
        }

    return result


# ============================================================
# JERARQUÍA DE SALAS (Procedimiento Documento Traspasos)
# ============================================================
# Orden de revisión de salas destino y prioridad de donantes por sala.
# Tokens deben coincidir con nombres en `warehouses` (case-insensitive).
SALA_CHECK_ORDER = [
    "NUBA 21",
    "EXPANDIA NUBA 06",
    "NUBA PRADO",
    "NUBA SHOPPING",
    "NUBA COMERCIO",
]

DONOR_PRIORITY = {
    "NUBA 21":          ["NUBA COMERCIO", "NUBA SHOPPING", "NUBA PRADO", "EXPANDIA NUBA 06"],
    "EXPANDIA NUBA 06": ["NUBA COMERCIO", "NUBA SHOPPING", "NUBA PRADO", "NUBA 21"],
    "NUBA PRADO":       ["NUBA COMERCIO", "NUBA SHOPPING", "EXPANDIA NUBA 06", "NUBA 21"],
    "NUBA SHOPPING":    ["NUBA COMERCIO", "NUBA PRADO", "EXPANDIA NUBA 06", "NUBA 21"],
    "NUBA COMERCIO":    ["NUBA SHOPPING", "NUBA PRADO", "EXPANDIA NUBA 06", "NUBA 21"],
}


def _resolve_sala_ids(warehouses):
    """Map sala name → wh_id (str). Match exact, case-insensitive."""
    by_name = {}
    for w in warehouses:
        if w.get("id") is None:
            continue
        nm = str(w.get("name", "")).strip().upper()
        by_name[nm] = str(w["id"])
    out = {}
    for sala in SALA_CHECK_ORDER:
        wid = by_name.get(sala.upper())
        if wid:
            out[sala] = wid
    return out


def analyze_transfers_by_hierarchy(products_list, warehouses):
    """
    Procedimiento del documento Traspasos:
      1. Por cada sala (NUBA21 → NUBA06 → PRADO → SHOPPING → COMERCIO):
         - si la sala tiene stock > 0: continuar (no requiere traspaso).
         - si no tiene stock:
             * verificar regla (orderpoint). Si tiene regla y no tiene
               pending/transit (nota pendiente) → alerta FALLAS EN LA REGLA.
             * recorrer donantes en orden de prioridad; el primer donante con
               `ventas_30d - stock_actual < 0` (excedente) genera traspaso
               por qty = stock_donor - ventas_donor (la diferencia × -1).
             * si ningún donante tiene excedente → TERMINA EL PROCESO para
               esa sala (sin traspaso).
      2. El stock de donantes se decrementa entre salas destino para evitar
         doble asignación dentro del mismo producto.

    Returns:
        {
          "products": [
             {
               "product_id", "product_name", "product_barcode",
               "transfers": [ {source_id, source_name, dest_id, dest_name,
                                qty, ventas_30d_donor, stock_donor} ],
               "alerts":    [ {dest_id, dest_name, type:"FALLAS EN LA REGLA",
                                rule:{min,max}} ]
             }, ...
          ],
          "global_stats": {...}
        }
    """
    import math as _math

    sala_ids = _resolve_sala_ids(warehouses)
    if not sala_ids:
        return {
            "analysis_result": "Salas no resueltas en warehouses.",
            "products": [],
            "global_stats": {"total": len(products_list), "withSuggestions": 0},
        }

    wh_names = {str(w["id"]): w.get("name", "—") for w in warehouses if w.get("id") is not None}
    sala_id_set = set(sala_ids.values())

    out_products = []
    total_transfers = 0
    total_alerts = 0

    for product in products_list:
        pid = str(product.get("id"))
        p_name = product.get("name", "N/A")
        barcode = product.get("barcode", "")

        stock_by_wh = product.get("stock_by_wh", {}) or {}
        sales_by_wh = product.get("sales_by_wh", {}) or {}
        pending_by_wh = product.get("pending_by_wh", {}) or {}
        transit_by_wh = product.get("transit_in_by_wh", {}) or {}
        orderpoints = product.get("orderpoints_by_wh", {}) or {}

        # Stock mutable de salas donantes
        donor_stock = {sid: float(stock_by_wh.get(sid, 0) or 0) for sid in sala_id_set}

        transfers = []
        alerts = []

        for sala_name in SALA_CHECK_ORDER:
            dest_id = sala_ids.get(sala_name)
            if not dest_id:
                continue

            if donor_stock.get(dest_id, 0) > 0:
                # Sala con stock → no requiere traspaso
                continue

            # Sala sin stock. ¿Tiene regla?
            rule = orderpoints.get(dest_id)
            pending_qty = float(pending_by_wh.get(dest_id, 0) or 0)
            transit_qty = float(transit_by_wh.get(dest_id, 0) or 0)

            if rule and pending_qty <= 0 and transit_qty <= 0:
                alerts.append({
                    "dest_id": dest_id,
                    "dest_name": wh_names.get(dest_id, sala_name),
                    "type": "FALLAS EN LA REGLA",
                    "rule": {"min": rule.get("min"), "max": rule.get("max")},
                })
                total_alerts += 1

            # Buscar donante con excedente: ventas_30d - stock < 0
            for donor_name in DONOR_PRIORITY.get(sala_name, []):
                src_id = sala_ids.get(donor_name)
                if not src_id or src_id == dest_id:
                    continue
                src_stock = donor_stock.get(src_id, 0)
                src_sales = float(sales_by_wh.get(src_id, 0) or 0)
                diff = src_sales - src_stock
                if diff < 0:
                    qty = _math.floor(-diff)
                    if qty < 1:
                        # Excedente fraccional <1 → no traspasable, sigue al próximo donante
                        continue
                    qty = min(qty, _math.floor(src_stock))
                    if qty < 1:
                        continue
                    donor_stock[src_id] -= qty
                    donor_stock[dest_id] += qty
                    transfers.append({
                        "source_id": src_id,
                        "source_name": wh_names.get(src_id, donor_name),
                        "dest_id": dest_id,
                        "dest_name": wh_names.get(dest_id, sala_name),
                        "qty": qty,
                        "ventas_30d_donor": round(src_sales, 2),
                        "stock_donor": round(src_stock, 2),
                        "rule_followed": "ventas - stock < 0 → diff × -1",
                    })
                    total_transfers += 1
                    break  # primer donante con excedente → fin para esta sala
                # diff >= 0 → siguiente donante

        if transfers or alerts:
            out_products.append({
                "product_id": pid,
                "product_name": p_name,
                "product_barcode": barcode,
                "transfers": transfers,
                "alerts": alerts,
                "stock_by_wh": {sid: stock_by_wh.get(sid, 0) for sid in sala_id_set},
                "sales_by_wh": {sid: sales_by_wh.get(sid, 0) for sid in sala_id_set},
            })

    return {
        "analysis_result": (
            f"Jerarquía aplicada. {len(out_products)} productos con traspaso/alerta. "
            f"{total_transfers} traspasos, {total_alerts} alertas FALLAS EN LA REGLA."
        ),
        "products": out_products,
        "global_stats": {
            "total": len(products_list),
            "withSuggestions": len(out_products),
            "transfers": total_transfers,
            "alerts": total_alerts,
            "salas_resolved": list(sala_ids.keys()),
        },
    }
