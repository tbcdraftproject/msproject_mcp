"""Exportador de informes ejecutivos HTML5 interactivos 100% autocontenidos (offline).

No referencia CDNs externos ni fuentes remotas para funcionar en PCs de obra sin
acceso a Internet. Incluye KPIs ejecutivos, comparativa What-If opcional (con Curva S
superpuesta), Mini-Gantt CPM filtrable con fechas reales de calendario y tooltip,
Curva S SVG mensual, desglose por capítulos, recursos nivelados, indicadores DCMA-14
y calendario de festivos aplicados en el plazo.
"""

from __future__ import annotations

from datetime import datetime, timezone
import html
import json
from typing import TYPE_CHECKING, Any

from msproject_mcp.proposal_store import _compute_monthly_s_curve, _is_pure_loe_element
from msproject_mcp.resource_planner import build_proposal_resource_plan
from msproject_mcp.risk_simulator import simulate_proposal_monte_carlo
from msproject_mcp.work_calendar import summarize_calendar_window

if TYPE_CHECKING:
    from msproject_mcp.proposal_store import ProposalStore


def _safe_json_for_script(obj: Any) -> str:
    return json.dumps(obj, ensure_ascii=False, default=str).replace("</", "<\\/")


def _fmt_eur(val: float) -> str:
    return f"{float(val):,.2f} €".replace(",", "_").replace(".", ",").replace("_", ".")


def export_proposal_dashboard_html(
    store: ProposalStore,
    propuesta_id: str | None = None,
    *,
    fecha_inicio: str = "2027-01-11",
    comparar_con_id: str | None = None,
) -> tuple[str, dict[str, Any]]:
    """Genera un Dashboard HTML5 ejecutivo autocontenido para una propuesta."""
    prop = store.get_proposal_snapshot(propuesta_id)
    if prop is None:
        raise ValueError(
            f"No existe la propuesta {propuesta_id!r}."
            if propuesta_id
            else "No hay ninguna propuesta activa para exportar."
        )

    pid = str(prop["propuesta_id"])
    version = int(prop.get("version") or 1)
    plan = prop.get("plan") or {}
    cfg = prop.get("config") or {}
    all_els = list(plan.get("elementos") or [])
    _tasks, cpm_by_code = store._build_audit_tasks_from_proposal(prop)

    dm = max(1.0, float(cfg.get("dias_laborables_mes") or 22.0))
    dur_net = float(plan.get("duracion_estimada_red_dias") or 0.0)
    eff_start = str(
        fecha_inicio or prop.get("fecha_inicio_referencia") or "2027-01-11"
    ).strip()[:10]
    cal_win = summarize_calendar_window(
        prop.get("calendario_config"),
        fecha_inicio=eff_start,
        duracion_red_dias=dur_net,
    )
    curva_s = _compute_monthly_s_curve(all_els, cpm_by_code, dm, net_duration_days=dur_net)

    bac_total = round(float(plan.get("bac_total_con_ci") or 0.0), 2)
    cobertura = round(float(plan.get("cobertura_presupuestaria_pct") or 0.0), 2)
    escenario_lbl = str(prop.get("escenario_etiqueta") or "").strip()
    source_name = str(
        cfg.get("nombre_resumen_raiz")
        or plan.get("origen_identificador")
        or f"Propuesta {pid} v{version}"
    ).strip()

    # Elementos para Mini-Gantt CPM
    gantt_rows: list[dict[str, Any]] = []
    chapters_map: dict[str, dict[str, Any]] = {}
    crit_count = 0
    for idx, el in enumerate(all_els, start=1):
        code = str(el.get("codigo_elemento") or f"EE-{idx}")
        cpm = cpm_by_code.get(code) or {}
        dur_d = round(float(el.get("duracion_dias") or 0.0), 2)
        es_d = round(float(cpm.get("es_dias", 0.0)), 2)
        ef_d = round(float(cpm.get("ef_dias", es_d + dur_d)), 2)
        slack_d = round(float(cpm.get("holgura_total_dias", 0.0)), 2)
        is_loe = _is_pure_loe_element(el)
        is_crit = bool(cpm.get("critica", False)) and not is_loe
        if is_crit:
            crit_count += 1
        bac_el = round(float(el.get("bac_coste_con_ci") or 0.0), 2)
        cap = str(el.get("capitulo_origen_wbs") or el.get("capitulo_padre_wbs") or "SIN_CAP").strip()
        gantt_rows.append(
            {
                "orden": int(el.get("orden") or idx),
                "codigo": code,
                "nombre": str(el.get("nombre_tarea") or code),
                "capitulo": cap,
                "duracion_dias": dur_d,
                "es_dias": es_d,
                "ef_dias": ef_d,
                "holgura_dias": slack_d,
                "critica": is_crit,
                "es_loe": is_loe,
                "bac": bac_el,
                "predecesoras": list(el.get("predecesoras_internas") or []),
                "partidas": int(el.get("num_partidas_condensadas") or 0),
            }
        )
        ch = chapters_map.setdefault(
            cap,
            {"capitulo": cap, "elementos": 0, "criticos": 0, "bac": 0.0, "es_min": es_d, "ef_max": ef_d},
        )
        ch["elementos"] += 1
        if is_crit:
            ch["criticos"] += 1
        ch["bac"] += bac_el
        ch["es_min"] = min(ch["es_min"], es_d)
        ch["ef_max"] = max(ch["ef_max"], ef_d)

    chapters_list = []
    for ch in sorted(chapters_map.values(), key=lambda x: x["capitulo"]):
        chapters_list.append(
            {
                "capitulo": ch["capitulo"],
                "elementos": ch["elementos"],
                "criticos": ch["criticos"],
                "bac": round(ch["bac"], 2),
                "pct_bac": round((ch["bac"] / bac_total) * 100.0, 2) if bac_total > 0 else 0.0,
                "es_min": round(ch["es_min"], 1),
                "ef_max": round(ch["ef_max"], 1),
            }
        )

    # Recursos nivelados
    recursos_resumen: dict[str, Any] = {}
    recursos_catalogo: list[dict[str, Any]] = []
    try:
        bc3_doc = store._load_bc3_cached_if_applicable(prop)
        r_plan = build_proposal_resource_plan(prop, bc3_doc=bc3_doc, cpm_by_code=cpm_by_code)
        recursos_resumen = dict(r_plan.get("resumen") or {})
        recursos_catalogo = [
            {
                "nombre": str(r.get("nombre_recurso") or ""),
                "grupo": str(r.get("grupo") or ""),
                "tipo": str(r.get("tipo_recurso") or "trabajo"),
                "tarifa": round(float(r.get("tarifa_estandar") or 0.0), 2),
                "max_u": round(float(r.get("unidades_maximas") or 0.0), 2),
                "pico_u": round(float(r.get("pico_unidades") or 0.0), 2),
                "horas": round(float(r.get("total_horas_o_cantidad") or 0.0), 2),
                "coste": round(float(r.get("total_coste_estimado") or 0.0), 2),
                "sobreasignado": bool(r.get("sobreasignado", False)),
            }
            for r in (r_plan.get("catalogo_recursos") or [])
            if r.get("activo", True)
        ]
    except Exception:
        pass

    # Auditoría DCMA-14 determinista
    dcma_score = 0.0
    dcma_grade = "—"
    dcma_inds: list[dict[str, Any]] = []
    try:
        audit = store.auditar_propuesta(propuesta_id=pid)
        if audit.get("status") == "ok":
            dcma_score = float(audit.get("indice_calidad_global") or 0.0)
            dcma_grade = str(audit.get("calificacion") or "—")
            dcma_inds = [
                {
                    "codigo": str(ind.get("id") or ind.get("codigo") or ""),
                    "nombre": str(ind.get("nombre") or ""),
                    "valor": f"{ind.get('valor', 0)}{ind.get('unidad', '')}",
                    "umbral": f"{ind.get('umbral', 0)}{ind.get('unidad', '')}",
                    "estado": "OK" if ind.get("cumple", True) else "Alerta",
                    "nota": f"{ind.get('tareas_afectadas', 0)} afectadas",
                }
                for ind in (audit.get("indicadores_dcma") or [])
            ]
    except Exception:
        pass

    # Simulación Monte Carlo (reutilizar caché si coincide versión y fecha de inicio)
    riesgo_mc: dict[str, Any] | None = None
    try:
        cached_mc = prop.get("ultima_simulacion_riesgo")
        if (
            isinstance(cached_mc, dict)
            and cached_mc.get("status") == "ok"
            and int(cached_mc.get("version") or -1) == version
            and cached_mc.get("fecha_inicio_laboral") == cal_win["fecha_inicio_laboral"]
        ):
            riesgo_mc = cached_mc
        else:
            mc_res = simulate_proposal_monte_carlo(
                prop,
                config_override={"iteraciones": 1000},
                fecha_inicio=eff_start,
            )
            if mc_res.get("status") == "ok":
                riesgo_mc = mc_res
    except Exception:
        riesgo_mc = None

    # Comparativa What-If opcional
    comparison_payload: dict[str, Any] | None = None
    if comparar_con_id and str(comparar_con_id).strip():
        comp_res = store.comparar_propuestas(
            propuesta_base_id=str(comparar_con_id).strip(),
            propuesta_comparada_id=pid,
            fecha_inicio=eff_start,
        )
        if comp_res.get("status") == "ok":
            comparison_payload = comp_res

    generated_at = datetime.now(timezone.utc).strftime("%Y-%m-%d %H:%M UTC")
    payload = {
        "propuesta_id": pid,
        "version": version,
        "escenario_etiqueta": escenario_lbl,
        "source_name": source_name,
        "generated_at": generated_at,
        "fecha_inicio": cal_win["fecha_inicio_laboral"],
        "dias_laborables_mes": dm,
        "duracion_red_dias": round(dur_net, 2),
        "duracion_meses": round(dur_net / dm, 2),
        "bac_total": bac_total,
        "cobertura_pct": cobertura,
        "total_elementos": len(all_els),
        "total_criticos": crit_count,
        "calendario": cal_win,
        "curva_s": curva_s,
        "elementos": gantt_rows,
        "capitulos": chapters_list,
        "recursos_resumen": recursos_resumen,
        "recursos": recursos_catalogo,
        "dcma_score": round(dcma_score, 1),
        "dcma_grade": dcma_grade,
        "dcma_indicadores": dcma_inds,
        "riesgo_mc": riesgo_mc,
        "rcpsp_info": (
            prop["ultima_nivelacion_rcpsp"]
            if isinstance(prop.get("ultima_nivelacion_rcpsp"), dict)
            and int(prop["ultima_nivelacion_rcpsp"].get("version") or -1) == version
            else None
        ),
        "comparativa": comparison_payload,
    }

    title_txt = html.escape(f"Dashboard Ejecutivo — {source_name} ({pid} v{version})")
    scenario_badge = (
        f'<span class="pill accent">{html.escape(escenario_lbl)}</span>' if escenario_lbl else ""
    )
    cal_badge_cls = "pill ok" if cal_win.get("personalizado") else "pill"
    cal_summary_txt = html.escape(
        f"{cal_win['perfil_nombre']} · {cal_win['festivos_en_plazo_count']} fest."
        + (f" · Verano: {cal_win['jornada_verano']}" if cal_win.get("jornada_verano") != "ninguna" else "")
    )
    comp_section_html = (
        """
    <section class="panel" id="whatIfSection">
      <div class="panel-head">
        <h2>Comparativa What-If (Base vs. Escenario Actual)</h2>
        <span id="whatIfSub" class="muted"></span>
      </div>
      <div id="whatIfKpis" class="kpi-grid"></div>
      <div class="chart-wrap" id="whatIfChart"></div>
      <div class="table-wrap">
        <table>
          <thead>
            <tr>
              <th>Código</th>
              <th>Actividad</th>
              <th class="num">Dur. Base (d)</th>
              <th class="num">Dur. Comp. (d)</th>
              <th class="num">Δ Dur. (d)</th>
              <th class="num">Crítica</th>
              <th class="num">Δ BAC (€)</th>
            </tr>
          </thead>
          <tbody id="whatIfDiffBody"></tbody>
        </table>
      </div>
    </section>"""
        if comparison_payload is not None
        else ""
    )

    data_json = _safe_json_for_script(payload)

    html_doc = f"""<!DOCTYPE html>
<html lang="es" data-theme="dark">
<head>
  <meta charset="utf-8" />
  <meta name="viewport" content="width=device-width, initial-scale=1" />
  <title>{title_txt}</title>
  <style>
    :root {{
      --bg: #0f172a;
      --panel: #1e293b;
      --panel-alt: #0b1220;
      --border: #334155;
      --text: #f1f5f9;
      --muted: #94a3b8;
      --accent: #38bdf8;
      --ok: #10b981;
      --warn: #f59e0b;
      --err: #ef4444;
      --violet: #a78bfa;
    }}
    html[data-theme="light"] {{
      --bg: #f8fafc;
      --panel: #ffffff;
      --panel-alt: #f1f5f9;
      --border: #cbd5e1;
      --text: #0f172a;
      --muted: #475569;
      --accent: #0284c7;
      --ok: #059669;
      --warn: #d97706;
      --err: #dc2626;
      --violet: #7c3aed;
    }}
    * {{ box-sizing: border-box; }}
    body {{
      margin: 0;
      font-family: system-ui, -apple-system, "Segoe UI", Roboto, sans-serif;
      background: var(--bg);
      color: var(--text);
      line-height: 1.45;
      font-size: 14px;
    }}
    header {{
      background: var(--panel);
      border-bottom: 1px solid var(--border);
      padding: 16px 24px;
      display: flex;
      justify-content: space-between;
      align-items: center;
      flex-wrap: wrap;
      gap: 12px;
    }}
    header h1 {{ margin: 0; font-size: 1.25rem; }}
    .header-meta {{ display: flex; flex-wrap: wrap; gap: 8px; align-items: center; margin-top: 4px; font-size: 0.82rem; color: var(--muted); }}
    .actions {{ display: flex; gap: 8px; flex-wrap: wrap; }}
    button {{
      border: 1px solid var(--border);
      background: var(--panel-alt);
      color: var(--text);
      border-radius: 6px;
      padding: 6px 12px;
      cursor: pointer;
      font-size: 0.82rem;
      font-weight: 600;
    }}
    button:hover {{ border-color: var(--accent); }}
    main {{ max-width: 1440px; margin: 0 auto; padding: 18px 24px 40px; display: flex; flex-direction: column; gap: 18px; }}
    .pill {{
      display: inline-block;
      padding: 2px 9px;
      border-radius: 999px;
      font-size: 0.74rem;
      font-weight: 700;
      background: var(--panel-alt);
      border: 1px solid var(--border);
      color: var(--text);
    }}
    .pill.accent {{ border-color: var(--accent); color: var(--accent); }}
    .pill.ok {{ border-color: var(--ok); color: var(--ok); }}
    .pill.warn {{ border-color: var(--warn); color: var(--warn); }}
    .pill.err {{ border-color: var(--err); color: var(--err); }}
    .kpi-grid {{
      display: grid;
      grid-template-columns: repeat(auto-fit, minmax(195px, 1fr));
      gap: 10px;
    }}
    .kpi-card {{
      background: var(--panel);
      border: 1px solid var(--border);
      border-radius: 10px;
      padding: 12px 14px;
    }}
    .kpi-card .lbl {{ font-size: 0.72rem; text-transform: uppercase; letter-spacing: 0.04em; color: var(--muted); }}
    .kpi-card .val {{ font-size: 1.18rem; font-weight: 800; margin-top: 3px; }}
    .kpi-card .sub {{ font-size: 0.75rem; color: var(--muted); margin-top: 2px; }}
    .panel {{
      background: var(--panel);
      border: 1px solid var(--border);
      border-radius: 10px;
      padding: 16px;
    }}
    .panel-head {{
      display: flex;
      justify-content: space-between;
      align-items: center;
      flex-wrap: wrap;
      gap: 10px;
      margin-bottom: 12px;
    }}
    .panel h2 {{ margin: 0; font-size: 1rem; }}
    .muted {{ color: var(--muted); font-size: 0.8rem; }}
    .filters {{ display: flex; flex-wrap: wrap; gap: 8px; align-items: center; font-size: 0.82rem; }}
    .filters input[type="text"], .filters select {{
      background: var(--panel-alt);
      color: var(--text);
      border: 1px solid var(--border);
      border-radius: 6px;
      padding: 5px 8px;
      font-size: 0.8rem;
    }}
    .chart-wrap {{
      background: var(--panel-alt);
      border: 1px solid var(--border);
      border-radius: 8px;
      padding: 10px;
      overflow-x: auto;
      margin-bottom: 12px;
    }}
    .chart-wrap svg {{ width: 100%; min-width: 680px; height: auto; display: block; }}
    .gantt-wrap {{
      max-height: 520px;
      overflow: auto;
      border: 1px solid var(--border);
      border-radius: 8px;
      background: var(--panel-alt);
    }}
    .gantt-row {{
      display: grid;
      grid-template-columns: 280px 1fr;
      align-items: center;
      border-bottom: 1px solid rgba(148, 163, 184, 0.16);
      font-size: 0.77rem;
      min-height: 28px;
    }}
    .gantt-row:hover {{ background: rgba(56, 189, 248, 0.08); }}
    .gantt-lbl {{
      padding: 4px 8px;
      white-space: nowrap;
      overflow: hidden;
      text-overflow: ellipsis;
      border-right: 1px solid var(--border);
    }}
    .gantt-track {{ position: relative; height: 26px; width: 100%; }}
    .gantt-bar {{
      position: absolute;
      top: 6px;
      height: 14px;
      border-radius: 3px;
      background: #0ea5e9;
    }}
    .gantt-bar.crit {{ background: #ef4444; }}
    .gantt-bar.loe {{ background: #f59e0b; opacity: 0.78; }}
    .gantt-slack {{
      position: absolute;
      top: 12px;
      height: 2px;
      border-top: 2px dashed rgba(148, 163, 184, 0.7);
    }}
    #ganttTip {{
      position: fixed;
      pointer-events: none;
      display: none;
      background: var(--panel);
      border: 1px solid var(--accent);
      border-radius: 8px;
      padding: 8px 10px;
      font-size: 0.76rem;
      z-index: 99;
      max-width: 340px;
      box-shadow: 0 8px 24px rgba(0, 0, 0, 0.35);
    }}
    .table-wrap {{ overflow-x: auto; max-height: 360px; overflow-y: auto; }}
    table {{ width: 100%; border-collapse: collapse; font-size: 0.79rem; }}
    th, td {{ border-bottom: 1px solid var(--border); padding: 6px 8px; text-align: left; }}
    th {{ background: var(--panel-alt); position: sticky; top: 0; font-weight: 700; color: var(--muted); }}
    td.num, th.num {{ text-align: right; font-variant-numeric: tabular-nums; }}
    .two-col {{ display: grid; grid-template-columns: repeat(auto-fit, minmax(380px, 1fr)); gap: 16px; }}
    .holidays-list {{ display: flex; flex-wrap: wrap; gap: 6px; }}
    footer {{ text-align: center; color: var(--muted); font-size: 0.75rem; padding: 12px 0 24px; }}
    @media print {{
      header .actions, .filters {{ display: none !important; }}
      body {{ background: #ffffff; color: #0f172a; }}
      .panel, .kpi-card {{ break-inside: avoid; border-color: #cbd5e1; background: #ffffff; }}
      .gantt-wrap, .table-wrap {{ max-height: none; overflow: visible; }}
    }}
  </style>
</head>
<body>
  <header>
    <div>
      <h1>{html.escape(source_name)}</h1>
      <div class="header-meta">
        <span class="pill">{html.escape(pid)} · v{version}</span>
        {scenario_badge}
        <span class="{cal_badge_cls}">{cal_summary_txt}</span>
        <span>Inicio: <strong>{html.escape(cal_win['fecha_inicio_laboral'])}</strong> → Fin: <strong>{html.escape(cal_win['fecha_fin_estimada'])}</strong></span>
        <span>Generado: {html.escape(generated_at)}</span>
      </div>
    </div>
    <div class="actions">
      <button type="button" onclick="toggleTheme()">🌓 Tema</button>
      <button type="button" onclick="window.print()">🖨️ Imprimir / PDF</button>
    </div>
  </header>

  <main>
    <section class="kpi-grid" id="mainKpis"></section>
    {comp_section_html}

    <section class="panel">
      <div class="panel-head">
        <h2>Mini-Gantt CPM Interactivo (fechas reales de calendario)</h2>
        <div class="filters">
          <input id="gFilterText" type="text" placeholder="Filtrar código o actividad..." oninput="renderGantt()" />
          <select id="gFilterCap" onchange="renderGantt()"><option value="">Todos los capítulos</option></select>
          <label><input id="gFilterCrit" type="checkbox" onchange="renderGantt()" /> 🔥 Solo ruta crítica</label>
          <span id="gCountInfo" class="muted"></span>
        </div>
      </div>
      <div class="muted" style="margin-bottom:8px;">
        <span style="color:#ef4444;">■</span> Ruta crítica &nbsp;|&nbsp;
        <span style="color:#0ea5e9;">■</span> Actividad normal &nbsp;|&nbsp;
        <span style="color:#f59e0b;">■</span> Hamaca LOE &nbsp;|&nbsp;
        <span>---</span> Holgura total
      </div>
      <div id="ganttContainer" class="gantt-wrap"></div>
    </section>

    <section class="panel">
      <div class="panel-head">
        <h2>Curva S Mensual e Histograma de Producción</h2>
        <span id="sCurveSub" class="muted"></span>
      </div>
      <div class="chart-wrap" id="sCurveChart"></div>
      <div class="table-wrap">
        <table>
          <thead>
            <tr>
              <th>Mes</th>
              <th class="num">Días red</th>
              <th class="num">Producción (€)</th>
              <th class="num">% Mes</th>
              <th class="num">Acumulado (€)</th>
              <th class="num">% Acum.</th>
              <th class="num">EE activos</th>
            </tr>
          </thead>
          <tbody id="sCurveBody"></tbody>
        </table>
      </div>
    </section>

    <section class="panel" id="riskMcSection">
      <div class="panel-head">
        <h2>Riesgo de Plazo y Coste — Monte Carlo / Beta-PERT (P50 / P80 / P90 y Tornado)</h2>
        <span id="riskMcSub" class="muted"></span>
      </div>
      <div id="riskMcKpis" class="kpi-grid" style="margin-bottom:12px;"></div>
      <div class="two-col">
        <div class="chart-wrap" id="riskMcHistChart"></div>
        <div class="chart-wrap" id="riskMcTornadoChart"></div>
      </div>
      <div class="table-wrap">
        <table>
          <thead>
            <tr>
              <th>Código</th>
              <th>Actividad</th>
              <th class="num">Opt / ML / Pes (d)</th>
              <th class="num">CI %</th>
              <th class="num">Spearman ρ Plazo</th>
              <th class="num">Spearman ρ Coste</th>
              <th class="num">Swing (d / €)</th>
            </tr>
          </thead>
          <tbody id="riskMcBody"></tbody>
        </table>
      </div>
    </section>

    <div class="two-col">
      <section class="panel">
        <div class="panel-head"><h2>Desglose por Capítulos</h2></div>
        <div class="table-wrap">
          <table>
            <thead>
              <tr>
                <th>Capítulo</th>
                <th class="num">EE</th>
                <th class="num">Crít.</th>
                <th class="num">BAC (€)</th>
                <th class="num">% BAC</th>
                <th class="num">Ventana (d)</th>
              </tr>
            </thead>
            <tbody id="chaptersBody"></tbody>
          </table>
        </div>
      </section>

      <section class="panel">
        <div class="panel-head">
          <h2>Auditoría DCMA-14</h2>
          <span id="dcmaBadge" class="pill"></span>
        </div>
        <div class="table-wrap">
          <table>
            <thead>
              <tr>
                <th>Código</th>
                <th>Indicador</th>
                <th class="num">Valor</th>
                <th class="num">Objetivo</th>
                <th>Estado</th>
              </tr>
            </thead>
            <tbody id="dcmaBody"></tbody>
          </table>
        </div>
      </section>
    </div>

    <section class="panel">
      <div class="panel-head">
        <h2>Catálogo de Recursos Activos</h2>
        <span id="resSub" class="muted"></span>
      </div>
      <div class="table-wrap">
        <table>
          <thead>
            <tr>
              <th>Recurso</th>
              <th>Grupo / Tipo</th>
              <th class="num">Tarifa (€)</th>
              <th class="num">Cap. Máx.</th>
              <th class="num">Pico</th>
              <th class="num">Horas</th>
              <th class="num">Coste Est. (€)</th>
              <th>Estado</th>
            </tr>
          </thead>
          <tbody id="resBody"></tbody>
        </table>
      </div>
    </section>

    <section class="panel">
      <div class="panel-head">
        <h2>Calendario Laboral y Festivos en el Plazo</h2>
        <span id="calMetaSub" class="muted"></span>
      </div>
      <div id="holidaysWrap" class="holidays-list"></div>
    </section>
  </main>

  <div id="ganttTip"></div>
  <footer>Informe generado offline por MSProject_Gemini_Bridge · {html.escape(pid)} v{version} · Sin dependencias externas</footer>

  <script>
    const DATA = {data_json};
    const FESTIVOS_SET = new Set((DATA.calendario && DATA.calendario.festivos_fechas) || []);
    const SUMMER_MODE = (DATA.calendario && DATA.calendario.jornada_verano) || "ninguna";

    function esc(s) {{
      return String(s == null ? "" : s)
        .replace(/&/g, "&amp;")
        .replace(/</g, "&lt;")
        .replace(/>/g, "&gt;")
        .replace(/"/g, "&quot;")
        .replace(/'/g, "&#39;");
    }}
    function fmtEur(v) {{
      const n = Number(v || 0);
      return n.toLocaleString("es-ES", {{ minimumFractionDigits: 2, maximumFractionDigits: 2 }}) + " €";
    }}
    function fmtNum(v, d = 1) {{
      const n = Number(v || 0);
      return n.toLocaleString("es-ES", {{ minimumFractionDigits: 0, maximumFractionDigits: d }});
    }}
    function toggleTheme() {{
      const root = document.documentElement;
      root.dataset.theme = root.dataset.theme === "dark" ? "light" : "dark";
    }}

    function isoDate(dt) {{
      const y = dt.getFullYear();
      const m = String(dt.getMonth() + 1).padStart(2, "0");
      const d = String(dt.getDate()).padStart(2, "0");
      return y + "-" + m + "-" + d;
    }}
    function isNonWorking(dt) {{
      const wd = dt.getDay();
      if (wd === 0 || wd === 6) return true;
      return FESTIVOS_SET.has(isoDate(dt));
    }}
    function dayCapacityFactor(dt) {{
      if (SUMMER_MODE !== "intensiva_7h") return 1.0;
      const md = (dt.getMonth() + 1) * 100 + dt.getDate();
      return (md >= 715 && md <= 831) ? (420 / 480) : 1.0;
    }}
    function laborDayToDate(laborDay) {{
      const baseStr = DATA.fecha_inicio || "2027-01-11";
      const parts = baseStr.split("-").map(Number);
      const dt = new Date(parts[0] || 2027, (parts[1] || 1) - 1, parts[2] || 11);
      while (isNonWorking(dt)) dt.setDate(dt.getDate() + 1);
      let rem = Math.max(0, Number(laborDay || 0));
      let guard = 0;
      while (rem > 1e-6 && guard < 15000) {{
        guard++;
        if (!isNonWorking(dt)) {{
          const cap = dayCapacityFactor(dt);
          if (rem <= cap + 1e-6) return isoDate(dt);
          rem -= cap;
        }}
        dt.setDate(dt.getDate() + 1);
      }}
      while (isNonWorking(dt)) dt.setDate(dt.getDate() + 1);
      return isoDate(dt);
    }}

    function renderKpis() {{
      const rSum = DATA.recursos_resumen || {{}};
      const overN = Number(rSum.sobreasignados_count || 0);
      const kpis = [
        {{ lbl: "BAC Total (c/CI)", val: fmtEur(DATA.bac_total), sub: "Cobertura: " + fmtNum(DATA.cobertura_pct, 2) + "%" }},
        {{ lbl: "Plazo Red CPM", val: fmtNum(DATA.duracion_red_dias, 1) + " d", sub: fmtNum(DATA.duracion_meses, 2) + " m · " + DATA.calendario.dias_naturales + " días nat." }},
        {{ lbl: "Fechas Reales", val: DATA.calendario.fecha_fin_estimada, sub: "Inicio: " + DATA.calendario.fecha_inicio_laboral + " · " + DATA.calendario.festivos_en_plazo_count + " fest." }},
        {{ lbl: "Elementos / Ruta Crítica", val: DATA.total_criticos + " / " + DATA.total_elementos, sub: (DATA.total_elementos ? fmtNum(100 * DATA.total_criticos / DATA.total_elementos, 1) : "0") + "% críticos" }},
        {{ lbl: "Pico Curva S", val: "Mes " + DATA.curva_s.mes_pico, sub: fmtEur(DATA.curva_s.coste_pico_mensual) + " (" + fmtNum(DATA.curva_s.ratio_pico_promedio, 2) + "x)" }},
        {{ lbl: "Recursos y Horas", val: fmtNum(rSum.total_horas_trabajo || 0, 0) + " h", sub: (rSum.total_recursos_activos || 0) + " act. · " + overN + " sobreasig." }},
        {{ lbl: "Calidad DCMA-14", val: fmtNum(DATA.dcma_score, 1) + " / 100", sub: DATA.dcma_grade || "—" }},
      ];
      document.getElementById("mainKpis").innerHTML = kpis.map(k =>
        '<div class="kpi-card"><div class="lbl">' + esc(k.lbl) + '</div><div class="val">' + esc(k.val) + '</div><div class="sub">' + esc(k.sub) + '</div></div>'
      ).join("");
    }}

    function renderComparison() {{
      const comp = DATA.comparativa;
      if (!comp) return;
      const b = comp.base, c = comp.comparada, d = comp.deltas;
      document.getElementById("whatIfSub").textContent =
        "Base: " + b.propuesta_id + " (" + b.escenario_etiqueta + ") vs Actual: " + c.propuesta_id + " (" + c.escenario_etiqueta + ")";
      const dColor = v => v < 0 ? "color:#10b981;" : (v > 0 ? "color:#ef4444;" : "");
      const sgn = v => (v > 0 ? "+" : "") + fmtNum(v, 2);
      const cards = [
        {{ lbl: "Plazo Laborable", val: fmtNum(c.duracion_dias, 1) + " d", sub: "Base: " + fmtNum(b.duracion_dias, 1) + " d · Δ " + sgn(d.duracion_dias) + " d (" + sgn(d.duracion_dias_pct) + "%)", style: dColor(d.duracion_dias) }},
        {{ lbl: "Fin Estimado", val: c.fecha_fin_estimada, sub: "Base: " + b.fecha_fin_estimada + " · Δ " + (d.dias_naturales > 0 ? "+" : "") + d.dias_naturales + " d nat.", style: dColor(d.dias_naturales) }},
        {{ lbl: "BAC (c/CI)", val: fmtEur(c.bac_total_con_ci), sub: "Δ " + fmtEur(d.bac_total_con_ci), style: "" }},
        {{ lbl: "Pico Mensual", val: fmtNum(c.ratio_pico_promedio, 2) + "x", sub: "Base: " + fmtNum(b.ratio_pico_promedio, 2) + "x · Δ " + fmtEur(d.coste_pico_mensual), style: dColor(d.ratio_pico_promedio) }},
        {{ lbl: "Calidad DCMA-14", val: fmtNum(c.dcma_score, 1) + " / 100", sub: "Base: " + fmtNum(b.dcma_score, 1) + " · Δ " + sgn(d.dcma_score), style: d.dcma_score > 0 ? "color:#10b981;" : (d.dcma_score < 0 ? "color:#ef4444;" : "") }},
        {{ lbl: "Horas / Recursos", val: fmtNum(c.total_horas_trabajo, 0) + " h", sub: "Base: " + fmtNum(b.total_horas_trabajo, 0) + " h · Δ " + sgn(d.total_horas_trabajo) + " h", style: "" }},
      ];
      document.getElementById("whatIfKpis").innerHTML = cards.map(k =>
        '<div class="kpi-card"><div class="lbl">' + esc(k.lbl) + '</div><div class="val" style="' + k.style + '">' + esc(k.val) + '</div><div class="sub">' + esc(k.sub) + '</div></div>'
      ).join("");

      const serie = comp.curva_s_comparada || [];
      if (serie.length) {{
        const W = 820, H = 250, pL = 64, pR = 52, pT = 22, pB = 34;
        const cW = W - pL - pR, cH = H - pT - pB;
        const maxVal = Math.max(1, ...serie.map(s => Math.max(s.base_mensual, s.comp_mensual)));
        const step = cW / serie.length;
        const bw = Math.max(3, step * 0.36);
        let bars = "", ptsB = [], ptsC = [], labels = "";
        serie.forEach((s, i) => {{
          const cx = pL + i * step + step / 2;
          const hB = (s.base_mensual / maxVal) * cH;
          const hC = (s.comp_mensual / maxVal) * cH;
          bars += '<rect x="' + (cx - bw - 1) + '" y="' + (pT + cH - hB) + '" width="' + bw + '" height="' + hB + '" fill="#64748b" opacity="0.65" />';
          bars += '<rect x="' + (cx + 1) + '" y="' + (pT + cH - hC) + '" width="' + bw + '" height="' + hC + '" fill="#0ea5e9" opacity="0.82" />';
          ptsB.push(cx.toFixed(1) + "," + (pT + cH - (s.base_acum_pct / 100) * cH).toFixed(1));
          ptsC.push(cx.toFixed(1) + "," + (pT + cH - (s.comp_acum_pct / 100) * cH).toFixed(1));
          if (serie.length <= 24 || i % 2 === 0 || i === serie.length - 1) {{
            labels += '<text x="' + cx + '" y="' + (H - 12) + '" text-anchor="middle" fill="#94a3b8" font-size="10">' + esc(s.etiqueta) + '</text>';
          }}
        }});
        const svg =
          '<svg viewBox="0 0 ' + W + ' ' + H + '">' +
          '<text x="' + pL + '" y="14" fill="#94a3b8" font-size="10">■ Base (' + esc(b.propuesta_id) + ')  </text>' +
          '<text x="' + (pL + 135) + '" y="14" fill="#0ea5e9" font-size="10">■ Actual (' + esc(c.propuesta_id) + ')</text>' +
          '<line x1="' + pL + '" y1="' + (pT + cH) + '" x2="' + (W - pR) + '" y2="' + (pT + cH) + '" stroke="#475569" />' +
          bars +
          '<polyline fill="none" stroke="#94a3b8" stroke-width="2" stroke-dasharray="5,4" points="' + ptsB.join(" ") + '" />' +
          '<polyline fill="none" stroke="#10b981" stroke-width="2.5" points="' + ptsC.join(" ") + '" />' +
          labels +
          '</svg>';
        document.getElementById("whatIfChart").innerHTML = svg;
      }}
      const diffs = (comp.diferencias_elementos || []).slice(0, 60);
      document.getElementById("whatIfDiffBody").innerHTML = diffs.length
        ? diffs.map(r =>
            '<tr><td><code>' + esc(r.codigo_elemento) + '</code></td><td>' + esc(r.nombre_tarea) +
            '</td><td class="num">' + fmtNum(r.dur_base, 1) + '</td><td class="num">' + fmtNum(r.dur_comp, 1) +
            '</td><td class="num" style="' + dColor(r.delta_duracion_dias) + '">' + (r.delta_duracion_dias > 0 ? "+" : "") + fmtNum(r.delta_duracion_dias, 1) +
            '</td><td class="num">' + (r.cambio_critica ? (r.critica_comp ? "⚠️ Nueva" : "✅ Sale") : (r.critica_comp ? "🔥 Sí" : "—")) +
            '</td><td class="num">' + fmtEur(r.delta_bac) + '</td></tr>'
          ).join("")
        : '<tr><td colspan="7" class="muted" style="text-align:center;">Sin diferencias entre escenarios.</td></tr>';
    }}

    function populateChapterFilter() {{
      const sel = document.getElementById("gFilterCap");
      const caps = (DATA.capitulos || []).map(c => c.capitulo);
      sel.innerHTML = '<option value="">Todos los capítulos</option>' + caps.map(c => '<option value="' + esc(c) + '">' + esc(c) + '</option>').join("");
    }}

    function renderGantt() {{
      const needle = (document.getElementById("gFilterText").value || "").trim().toLowerCase();
      const cap = document.getElementById("gFilterCap").value || "";
      const onlyCrit = document.getElementById("gFilterCrit").checked;
      const rows = (DATA.elementos || []).filter(el => {{
        if (cap && el.capitulo !== cap) return false;
        if (onlyCrit && !el.critica) return false;
        if (needle && !(el.codigo + " " + el.nombre).toLowerCase().includes(needle)) return false;
        return true;
      }});
      document.getElementById("gCountInfo").textContent = rows.length + " de " + (DATA.elementos || []).length + " EE";
      const maxD = Math.max(1, Number(DATA.duracion_red_dias || 1), ...rows.map(r => Math.max(r.ef_dias, r.ef_dias + Math.max(0, r.holgura_dias))));
      const container = document.getElementById("ganttContainer");
      if (!rows.length) {{
        container.innerHTML = '<div style="padding:18px;text-align:center;" class="muted">Sin actividades para el filtro seleccionado.</div>';
        return;
      }}
      container.innerHTML = rows.map(el => {{
        const left = (el.es_dias / maxD) * 100;
        const w = Math.max(0.7, ((el.ef_dias - el.es_dias) / maxD) * 100);
        const slackW = (!el.critica && !el.es_loe && el.holgura_dias > 0) ? Math.min(100 - (left + w), (el.holgura_dias / maxD) * 100) : 0;
        const cls = el.es_loe ? "gantt-bar loe" : (el.critica ? "gantt-bar crit" : "gantt-bar");
        const sDate = laborDayToDate(el.es_dias);
        const fDate = laborDayToDate(el.ef_dias);
        const tipData = esc(JSON.stringify({{
          codigo: el.codigo,
          nombre: el.nombre,
          inicio: sDate,
          fin: fDate,
          dur: el.duracion_dias,
          holg: el.holgura_dias,
          bac: el.bac,
          preds: el.predecesoras,
          critica: el.critica,
          loe: el.es_loe
        }}));
        return '<div class="gantt-row" onmousemove="showTip(event, ' + tipData + ')" onmouseleave="hideTip()">' +
          '<div class="gantt-lbl"><code>' + esc(el.codigo) + '</code> ' + esc(el.nombre) + '</div>' +
          '<div class="gantt-track">' +
          '<div class="' + cls + '" style="left:' + left.toFixed(2) + '%;width:' + w.toFixed(2) + '%;"></div>' +
          (slackW > 0.3 ? '<div class="gantt-slack" style="left:' + (left + w).toFixed(2) + '%;width:' + slackW.toFixed(2) + '%;"></div>' : '') +
          '</div></div>';
      }}).join("");
    }}

    function showTip(ev, info) {{
      const tip = document.getElementById("ganttTip");
      tip.innerHTML = '<strong>' + esc(info.codigo) + ' — ' + esc(info.nombre) + '</strong><br/>' +
        'Fechas: <strong>' + esc(info.inicio) + '</strong> → <strong>' + esc(info.fin) + '</strong> (' + fmtNum(info.dur, 1) + ' d)<br/>' +
        'Holgura: ' + fmtNum(info.holg, 1) + ' d · BAC: ' + fmtEur(info.bac) + '<br/>' +
        'Tipo: ' + (info.loe ? "Hamaca LOE" : (info.critica ? "Ruta Crítica" : "Normal")) +
        (info.preds && info.preds.length ? '<br/>Pred.: ' + esc(info.preds.join(", ")) : '');
      tip.style.display = "block";
      tip.style.left = Math.min(window.innerWidth - 350, ev.clientX + 14) + "px";
      tip.style.top = Math.min(window.innerHeight - 130, ev.clientY + 14) + "px";
    }}
    function hideTip() {{ document.getElementById("ganttTip").style.display = "none"; }}

    function renderSCurve() {{
      const cs = DATA.curva_s || {{}};
      const serie = cs.serie_mensual || [];
      document.getElementById("sCurveSub").textContent =
        (cs.total_meses || 0) + " mes(es) · Promedio: " + fmtEur(cs.coste_promedio_mensual || 0) + " · Pico: Mes " + (cs.mes_pico || 0) + " (" + fmtNum(cs.ratio_pico_promedio || 0, 2) + "x)";
      if (!serie.length) {{
        document.getElementById("sCurveChart").innerHTML = '<div class="muted" style="text-align:center;">Sin serie mensual disponible.</div>';
        return;
      }}
      const W = 820, H = 260, pL = 68, pR = 52, pT = 20, pB = 34;
      const cW = W - pL - pR, cH = H - pT - pB;
      const maxM = Math.max(1, ...serie.map(x => Number(x.coste_mensual || 0)));
      const step = cW / serie.length;
      const bw = Math.max(4, step * 0.62);
      let bars = "", pts = [], labels = "";
      serie.forEach((s, i) => {{
        const cx = pL + i * step + step / 2;
        const bh = (Number(s.coste_mensual || 0) / maxM) * cH;
        const isPeak = s.mes === cs.mes_pico;
        bars += '<rect x="' + (cx - bw / 2) + '" y="' + (pT + cH - bh) + '" width="' + bw + '" height="' + bh + '" fill="' + (isPeak ? "#f59e0b" : "#0ea5e9") + '" opacity="0.82"><title>M' + s.mes + ': ' + fmtEur(s.coste_mensual) + ' (' + fmtNum(s.acumulado_pct, 1) + '%)</title></rect>';
        pts.push(cx.toFixed(1) + "," + (pT + cH - (Number(s.acumulado_pct || 0) / 100) * cH).toFixed(1));
        if (serie.length <= 24 || i % 2 === 0 || i === serie.length - 1) {{
          labels += '<text x="' + cx + '" y="' + (H - 12) + '" text-anchor="middle" fill="#94a3b8" font-size="10">M' + String(s.mes).padStart(2, "0") + '</text>';
        }}
      }});
      const grid = [0, 0.5, 1].map(f => {{
        const y = pT + cH - f * cH;
        return '<line x1="' + pL + '" y1="' + y + '" x2="' + (W - pR) + '" y2="' + y + '" stroke="rgba(148,163,184,0.2)" />' +
          '<text x="' + (W - pR + 6) + '" y="' + (y + 3) + '" fill="#10b981" font-size="10">' + Math.round(f * 100) + '%</text>';
      }}).join("");
      document.getElementById("sCurveChart").innerHTML =
        '<svg viewBox="0 0 ' + W + ' ' + H + '">' + grid + bars +
        '<polyline fill="none" stroke="#10b981" stroke-width="2.5" points="' + pts.join(" ") + '" />' +
        labels + '</svg>';
      document.getElementById("sCurveBody").innerHTML = serie.map(s =>
        '<tr><td><strong>M' + String(s.mes).padStart(2, "0") + '</strong></td><td class="num">' + fmtNum(s.dia_inicio, 0) + '–' + fmtNum(s.dia_fin, 0) +
        '</td><td class="num">' + fmtEur(s.coste_mensual) + '</td><td class="num">' + fmtNum(s.porcentaje_mensual, 2) +
        '%</td><td class="num">' + fmtEur(s.coste_acumulado) + '</td><td class="num">' + fmtNum(s.acumulado_pct, 2) +
        '%</td><td class="num">' + s.elementos_activos + '</td></tr>'
      ).join("");
    }}

    function renderTables() {{
      document.getElementById("chaptersBody").innerHTML = (DATA.capitulos || []).map(c =>
        '<tr><td><code>' + esc(c.capitulo) + '</code></td><td class="num">' + c.elementos + '</td><td class="num">' + c.criticos +
        '</td><td class="num">' + fmtEur(c.bac) + '</td><td class="num">' + fmtNum(c.pct_bac, 1) + '%</td><td class="num">' +
        fmtNum(c.es_min, 0) + '–' + fmtNum(c.ef_max, 0) + '</td></tr>'
      ).join("");

      const db = document.getElementById("dcmaBadge");
      db.textContent = fmtNum(DATA.dcma_score, 1) + " / 100 · " + DATA.dcma_grade;
      db.className = "pill " + (DATA.dcma_score >= 80 ? "ok" : (DATA.dcma_score >= 60 ? "warn" : "err"));
      document.getElementById("dcmaBody").innerHTML = (DATA.dcma_indicadores || []).map(ind => {{
        const st = String(ind.estado || "").toLowerCase();
        const cls = (st === "ok" || st === "aprobado") ? "ok" : (st === "alerta" || st === "warn" ? "warn" : "err");
        return '<tr><td><code>' + esc(ind.codigo) + '</code></td><td>' + esc(ind.nombre) + '</td><td class="num">' + esc(ind.valor) +
          '</td><td class="num">' + esc(ind.umbral) + '</td><td><span class="pill ' + cls + '">' + esc(ind.estado) + '</span></td></tr>';
      }}).join("");

      const rSum = DATA.recursos_resumen || {{}};
      const rcpspTxt = DATA.rcpsp_info
        ? (" · RCPSP (" + DATA.rcpsp_info.regla_seleccionada + "/" + DATA.rcpsp_info.esquema_seleccionado +
           "): " + fmtNum(DATA.rcpsp_info.plazo_antes_dias, 1) + " → " + fmtNum(DATA.rcpsp_info.plazo_despues_dias, 1) +
           " d (" + (Number(DATA.rcpsp_info.impacto_plazo_dias || 0) >= 0 ? "+" : "") + fmtNum(DATA.rcpsp_info.impacto_plazo_dias, 1) + " d)")
        : "";
      document.getElementById("resSub").textContent = (rSum.total_recursos_activos || 0) + " recursos · " + fmtNum(rSum.total_horas_trabajo || 0, 0) + " h · " + (rSum.sobreasignados_count || 0) + " sobreasignados" + rcpspTxt;
      document.getElementById("resBody").innerHTML = (DATA.recursos || []).map(r =>
        '<tr><td>' + esc(r.nombre) + '</td><td>' + esc(r.grupo || r.tipo) + '</td><td class="num">' + fmtEur(r.tarifa) +
        '</td><td class="num">' + fmtNum(r.max_u, 2) + '</td><td class="num">' + fmtNum(r.pico_u, 2) +
        '</td><td class="num">' + fmtNum(r.horas, 1) + '</td><td class="num">' + fmtEur(r.coste) +
        '</td><td><span class="pill ' + (r.sobreasignado ? "err" : "ok") + '">' + (r.sobreasignado ? "Sobreasig." : "OK") + '</span></td></tr>'
      ).join("") || '<tr><td colspan="8" class="muted" style="text-align:center;">Sin recursos activos calculados.</td></tr>';

      const cal = DATA.calendario || {{}};
      document.getElementById("calMetaSub").textContent =
        cal.perfil_nombre + " · Jornada verano: " + (cal.jornada_verano || "ninguna") + " · " + (cal.festivos_en_plazo_count || 0) + " festivo(s) laborable(s) descontados";
      const hols = cal.festivos_en_plazo || [];
      document.getElementById("holidaysWrap").innerHTML = hols.length
        ? hols.map(h => '<span class="pill">' + esc(h.fecha) + ' · ' + esc(h.nombre) + '</span>').join("")
        : '<span class="muted">Sin festivos descontados en este calendario (L-V 8h estándar).</span>';
    }}

    function renderRiskMc() {{
      const mc = DATA.riesgo_mc;
      const sec = document.getElementById("riskMcSection");
      if (!sec) return;
      if (!mc || mc.status !== "ok") {{
        sec.style.display = "none";
        return;
      }}
      const p = mc.plazo || {{}};
      const c = mc.coste || {{}};
      const j = mc.acoplamiento_jcl || {{}};
      const cfgMc = mc.config_aplicada || {{}};
      const amz = mc.amenazas_subcriticas || [];
      document.getElementById("riskMcSub").textContent =
        (cfgMc.iteraciones || 0) + " iter. · " + String(cfgMc.distribucion || "pert").toUpperCase() +
        " · Perfil " + (cfgMc.perfil_incertidumbre || "medio") + " · ρ(T,C)=" + fmtNum(j.correlacion_plazo_coste || 0, 2);

      const kpis = [
        {{ lbl: "Plazo Det. → P50", val: fmtNum(p.p50_dias, 1) + " d", sub: "Det: " + fmtNum(p.determinista_dias, 1) + " d · " + (p.fecha_fin_p50 || "—") }},
        {{ lbl: "Plazo P80 / P90", val: fmtNum(p.p80_dias, 1) + " / " + fmtNum(p.p90_dias, 1) + " d", sub: "P80: " + (p.fecha_fin_p80 || "—") + " (" + (p.contingencia_p80_dias >= 0 ? "+" : "") + fmtNum(p.contingencia_p80_dias, 1) + " d)" }},
        {{ lbl: "Coste P80 (Contingencia)", val: fmtEur(c.p80_eur), sub: (c.contingencia_p80_pct >= 0 ? "+" : "") + fmtNum(c.contingencia_p80_pct, 1) + "% sobre BAC (" + fmtEur(c.contingencia_p80_eur) + ")" }},
        {{ lbl: "Coste P90 / Prob. BAC", val: fmtEur(c.p90_eur), sub: "Prob. cumplir BAC: " + fmtNum(c.probabilidad_cumplir_bac_pct, 1) + "%" }},
        {{ lbl: "Confianza Conjunta JCL", val: "P80: " + fmtNum(j.probabilidad_conjunta_p80_pct, 1) + "%", sub: "Det: " + fmtNum(j.probabilidad_conjunta_determinista_pct, 1) + "% · P50: " + fmtNum(j.probabilidad_conjunta_p50_pct, 1) + "%" }},
        {{ lbl: "Amenazas Subcríticas", val: String(amz.length), sub: amz.length ? ("Top: " + amz[0].codigo_elemento + " (CI " + fmtNum(amz[0].indice_criticidad_pct, 0) + "%)") : "Sin merge bias ≥20%" }},
      ];
      document.getElementById("riskMcKpis").innerHTML = kpis.map(k =>
        '<div class="kpi-card"><div class="lbl">' + esc(k.lbl) + '</div><div class="val">' + esc(k.val) + '</div><div class="sub">' + esc(k.sub) + '</div></div>'
      ).join("");

      const hist = p.histograma || [];
      if (hist.length) {{
        const W = 520, H = 220, pL = 36, pR = 42, pT = 24, pB = 30;
        const cW = W - pL - pR, cH = H - pT - pB;
        const vMin = Number(hist[0].bin_inicio || 0);
        const vMax = Number(hist[hist.length - 1].bin_fin || vMin + 1);
        const span = Math.max(1e-6, vMax - vMin);
        const maxF = Math.max(1, ...hist.map(b => Number(b.frecuencia || 0)));
        const xOf = v => pL + ((v - vMin) / span) * cW;
        const bw = Math.max(3, cW / hist.length - 2);
        const bars = hist.map((b, i) => {{
          const cx = pL + (i + 0.5) * (cW / hist.length);
          const bh = (Number(b.frecuencia || 0) / maxF) * cH;
          return '<rect x="' + (cx - bw / 2).toFixed(1) + '" y="' + (pT + cH - bh).toFixed(1) + '" width="' + bw.toFixed(1) + '" height="' + bh.toFixed(1) + '" fill="#0ea5e9" opacity="0.72"><title>' + fmtNum(b.bin_inicio, 1) + '–' + fmtNum(b.bin_fin, 1) + ' d: ' + b.frecuencia + ' (' + fmtNum(b.acumulado_pct, 1) + '%)</title></rect>';
        }}).join("");
        const pts = hist.map((b, i) => {{
          const cx = pL + (i + 0.5) * (cW / hist.length);
          const y = pT + cH - (Number(b.acumulado_pct || 0) / 100) * cH;
          return cx.toFixed(1) + "," + y.toFixed(1);
        }}).join(" ");
        const marks = [
          {{ v: p.determinista_dias, l: "Det", c: "#94a3b8" }},
          {{ v: p.p50_dias, l: "P50", c: "#38bdf8" }},
          {{ v: p.p80_dias, l: "P80", c: "#f59e0b" }},
          {{ v: p.p90_dias, l: "P90", c: "#ef4444" }},
        ].map(m => {{
          const x = Math.min(W - pR, Math.max(pL, xOf(Number(m.v || 0))));
          return '<line x1="' + x.toFixed(1) + '" y1="' + pT + '" x2="' + x.toFixed(1) + '" y2="' + (pT + cH) + '" stroke="' + m.c + '" stroke-width="1.8" stroke-dasharray="4,3" />' +
            '<text x="' + x.toFixed(1) + '" y="' + (pT - 6) + '" text-anchor="middle" fill="' + m.c + '" font-size="10" font-weight="700">' + m.l + '</text>';
        }}).join("");
        const grid = [0, 0.5, 1].map(f => {{
          const y = pT + cH - f * cH;
          return '<line x1="' + pL + '" y1="' + y.toFixed(1) + '" x2="' + (W - pR) + '" y2="' + y.toFixed(1) + '" stroke="rgba(148,163,184,0.2)" />' +
            '<text x="' + (W - pR + 5) + '" y="' + (y + 3).toFixed(1) + '" fill="#10b981" font-size="9">' + Math.round(f * 100) + '%</text>';
        }}).join("");
        const xTicks = [0, 0.5, 1].map(f => {{
          const v = vMin + f * span;
          return '<text x="' + (pL + f * cW).toFixed(1) + '" y="' + (H - 9) + '" text-anchor="middle" fill="#94a3b8" font-size="10">' + fmtNum(v, 0) + ' d</text>';
        }}).join("");
        document.getElementById("riskMcHistChart").innerHTML =
          '<div class="muted" style="margin-bottom:4px;">Curva S de Probabilidad e Histograma de Plazo</div>' +
          '<svg viewBox="0 0 ' + W + ' ' + H + '">' + grid + bars + '<polyline fill="none" stroke="#10b981" stroke-width="2.2" points="' + pts + '" />' + marks + xTicks + '</svg>';
      }} else {{
        document.getElementById("riskMcHistChart").innerHTML = '<div class="muted" style="text-align:center;">Sin histograma disponible.</div>';
      }}

      const torn = (mc.tornado_plazo || []).slice(0, 8);
      if (torn.length) {{
        const rowH = 22, pL = 155, pR = 92, pT = 16, pB = 10;
        const W = 520, H = pT + pB + torn.length * rowH;
        const cW = W - pL - pR;
        const maxAbs = Math.max(0.1, ...torn.map(t => Math.abs(Number(t.correlacion_plazo || 0))));
        const rowsSvg = torn.map((t, idx) => {{
          const r = Number(t.correlacion_plazo || 0);
          const y = pT + idx * rowH;
          const bw = Math.max(2, (Math.abs(r) / maxAbs) * cW);
          const nm = (t.codigo_elemento + " " + (t.nombre_tarea || "")).slice(0, 22);
          return '<text x="' + (pL - 6) + '" y="' + (y + 14) + '" text-anchor="end" fill="#cbd5e1" font-size="10">' + esc(nm) + '</text>' +
            '<rect x="' + pL + '" y="' + (y + 4) + '" width="' + bw.toFixed(1) + '" height="13" rx="2" fill="' + (r >= 0 ? "#f59e0b" : "#38bdf8") + '" opacity="0.88"><title>' + esc(t.codigo_elemento) + ': ρ=' + fmtNum(r, 3) + ' · Swing ' + fmtNum(t.impacto_swing_dias, 1) + ' d</title></rect>' +
            '<text x="' + (W - pR + 6) + '" y="' + (y + 14) + '" fill="#94a3b8" font-size="10">ρ=' + fmtNum(r, 2) + ' · ' + fmtNum(t.impacto_swing_dias, 1) + ' d</text>';
        }}).join("");
        document.getElementById("riskMcTornadoChart").innerHTML =
          '<div class="muted" style="margin-bottom:4px;">Tornado de Sensibilidad Top-8 (Spearman ρ Plazo)</div>' +
          '<svg viewBox="0 0 ' + W + ' ' + H + '">' + rowsSvg + '</svg>';
      }} else {{
        document.getElementById("riskMcTornadoChart").innerHTML = '<div class="muted" style="text-align:center;">Sin impulsores estocásticos.</div>';
      }}

      document.getElementById("riskMcBody").innerHTML = torn.map(t =>
        '<tr><td><code>' + esc(t.codigo_elemento) + '</code></td><td>' + esc(t.nombre_tarea) +
        '</td><td class="num">' + fmtNum(t.optimista_dias, 1) + ' / ' + fmtNum(t.mas_probable_dias, 1) + ' / ' + fmtNum(t.pesimista_dias, 1) +
        '</td><td class="num">' + fmtNum(t.indice_criticidad_pct, 1) + '%</td><td class="num">' + fmtNum(t.correlacion_plazo, 2) +
        '</td><td class="num">' + fmtNum(t.correlacion_coste, 2) + '</td><td class="num">' + fmtNum(t.impacto_swing_dias, 1) + ' d / ' + fmtEur(t.impacto_swing_eur) + '</td></tr>'
      ).join("") || '<tr><td colspan="7" class="muted" style="text-align:center;">Sin datos de sensibilidad.</td></tr>';
    }}

    renderKpis();
    renderComparison();
    populateChapterFilter();
    renderGantt();
    renderSCurve();
    renderRiskMc();
    renderTables();
  </script>
</body>
</html>
"""
    meta = {
        "propuesta_id": pid,
        "version": version,
        "nombre_proyecto": source_name,
        "escenario_etiqueta": escenario_lbl or None,
        "comparado_con": str(comparar_con_id).strip() if comparison_payload is not None else None,
        "calendario_perfil": cal_win["config"]["perfil"],
        "festivos_en_plazo_count": cal_win["festivos_en_plazo_count"],
        "bac_total_con_ci": bac_total,
        "duracion_dias": round(dur_net, 2),
        "bytes": len(html_doc.encode("utf-8")),
    }
    return html_doc, meta
