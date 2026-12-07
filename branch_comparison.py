"""Comparación de facturación y KPIs sin modificar las vistas existentes."""
import unicodedata
import numpy as np
import pandas as pd
import streamlit as st


def status(value):
    if pd.isna(value):
        return "⚪ Sin objetivo"
    if value >= 1:
        return "🟢 En objetivo"
    if value >= .9:
        return "🟡 Cerca del objetivo"
    return "🔴 En riesgo"


def build_comparison(source, months, weeks, rep_selected, srv_selected):
    data = source[source["Mes"].isin(months) & source["Semana_Num"].isin(weeks)].copy()
    economic = data["Tipo_KPI"].eq("$")
    rep = data["KPI"].str.upper().eq("REPUESTOS")
    srv = data["KPI"].str.upper().eq("SERVICIOS")
    keep = ~(economic & (rep | srv))
    keep |= economic & rep & data["Categoria_KPI"].isin(rep_selected)
    keep |= economic & srv & data["Categoria_KPI"].isin(srv_selected)
    data = data[keep].copy()
    billing = data[economic.loc[data.index] & (rep.loc[data.index] | srv.loc[data.index])]
    summary = billing.groupby("Sucursal", as_index=False).agg(
        Facturación=("Real_val", "sum"), Objetivo=("Obj_val", "sum"))
    summary["Cumplimiento"] = summary["Facturación"].div(summary["Objetivo"]).where(summary["Objetivo"] > 0)
    summary["Brecha"] = summary["Objetivo"] - summary["Facturación"]
    summary["Estado"] = summary["Cumplimiento"].map(status)
    keys = ["Sucursal", "KPI", "Categoria_KPI", "Tipo_KPI"]
    kpis = data.groupby(keys, as_index=False).agg(
        Real=("Real_val", "sum"), Objetivo=("Obj_val", "sum"))
    # Los porcentajes de origen no son aditivos; no se inventa un ponderador.
    nonadditive = kpis["Tipo_KPI"].astype(str).str.contains("%", regex=False)
    kpis["Cumplimiento"] = kpis["Real"].div(kpis["Objetivo"]).where((kpis["Objetivo"] > 0) & ~nonadditive)
    kpis["Estado"] = kpis["Cumplimiento"].map(status)
    kpis.loc[nonadditive, ["Real", "Objetivo"]] = np.nan
    kpis.loc[nonadditive, "Estado"] = "⚪ Revisar ponderación"
    kpis["Indicador"] = kpis["KPI"] + " · " + kpis["Categoria_KPI"] + " (" + kpis["Tipo_KPI"] + ")"
    return summary.sort_values("Cumplimiento", ascending=False, na_position="last"), kpis


def matrix_cell(row):
    value = row["Cumplimiento"]
    return row["Estado"] if pd.isna(value) else row["Estado"].split()[0] + f" {value:.1%}"


def comparison_column_order(columns):
    """Prioriza conceptos pedidos y conserva el orden relativo del resto."""
    def priority(column):
        text = "".join(
            c for c in unicodedata.normalize("NFKD", str(column).casefold())
            if not unicodedata.combining(c)
        )
        if text == "facturacion total":
            return 0
        if "repuestos" in text and "mostrador" in text:
            return 1
        if "repuestos" in text and "taller" in text:
            return 2
        if "cpu" in text:
            return 3
        if "accesorio" in text:
            return 4
        if "neumatic" in text:
            return 5
        return 6
    return sorted(columns, key=priority)


def comparison_total_row(kpis, summary):
    """Calcula el total con importes, sin promediar porcentajes de sucursales."""
    totals = kpis.groupby("Indicador")[["Real", "Objetivo"]].sum(min_count=1)
    row = {}
    for indicator, values in totals.iterrows():
        value = values["Real"] / values["Objetivo"] if values["Objetivo"] > 0 else np.nan
        nonadditive = kpis.loc[kpis["Indicador"].eq(indicator), "Tipo_KPI"].astype(str).str.contains("%", regex=False).any()
        row[indicator] = "⚪ Revisar ponderación" if nonadditive else matrix_cell({"Cumplimiento": value, "Estado": status(value)})
    if not summary.empty:
        real = summary["Facturación"].sum()
        objective = summary["Objetivo"].sum()
        value = real / objective if objective > 0 else np.nan
        row["Facturación total"] = matrix_cell({"Cumplimiento": value, "Estado": status(value)})
    return row


def render_pinned_kpi_matrix(matrix, total_row):
    from st_aggrid import AgGrid, JsCode

    # El total se mantiene fuera de las filas que ordena el usuario.
    rows = matrix.reset_index()
    footer = {"Sucursal": "TOTAL POSTVENTA"}
    footer.update({c: total_row.get(c, "⚪ Sin datos") for c in matrix.columns})
    number_sort = JsCode("""function(a, b) {
        function numeric(v) {
            const match = String(v == null ? '' : v).match(/-?\\d+(?:[.,]\\d+)?/);
            return match ? Number(match[0].replace(',', '.')) : null;
        }
        const x = numeric(a), y = numeric(b);
        if (x === null && y === null) return String(a || '').localeCompare(String(b || ''), 'es');
        if (x === null) return -1;
        if (y === null) return 1;
        return x - y;
    }""")
    cell_style = JsCode("""function(p) {
        const v = String(p.value || '');
        const background = v.startsWith('🟢') ? '#dcfce7'
            : v.startsWith('🟡') ? '#fef3c7'
            : v.startsWith('🔴') ? '#fee2e2' : '#f1f5f9';
        return {backgroundColor: background, color: '#0f172a',
            fontWeight: p.node.rowPinned ? '700' : '400'};
    }""")
    branch_style = JsCode("""function(p) {
        return {color: '#000000', fontWeight: p.node.rowPinned ? '700' : '400'};
    }""")
    definitions = [{
        "field": "Sucursal", "headerName": "Sucursal", "pinned": "left",
        "width": 185, "minWidth": 170, "cellStyle": branch_style,
    }]
    for column in matrix.columns:
        definitions.append({
            "field": column, "headerName": column,
            "width": max(125, min(280, len(column) * 7 + 30)),
            "comparator": number_sort, "cellStyle": cell_style,
        })
    options = {
        "columnDefs": definitions,
        "defaultColDef": {"sortable": True, "resizable": True, "editable": False, "filter": False},
        "pinnedBottomRowData": [footer],
        "rowHeight": 35, "headerHeight": 40,
        "suppressFieldDotNotation": True,
        "suppressMovableColumns": True,
        "animateRows": False,
    }
    AgGrid(
        rows, gridOptions=options, height=max(300, 35 * (len(rows) + 2) + 60),
        theme="streamlit", fit_columns_on_grid_load=False,
        allow_unsafe_jscode=True, enable_enterprise_modules=False,
        update_on=[], key="compare_matrix_pinned",
    )


def render_branch_comparison(source, months, weeks, rep_selected, srv_selected, include_warranties):
    st.markdown("## Comparativo por sucursal")
    st.caption("Acumulado de las semanas seleccionadas. Compara todas las sucursales por defecto; el filtro lateral de sucursal no limita esta vista.")
    st.caption("Meses: " + ", ".join(months) + " · Semanas: " + ", ".join(map(str, weeks)) + (" · Con garantías" if include_warranties else " · Sin garantías"))
    summary, kpis = build_comparison(source, months, weeks, rep_selected, srv_selected)
    branches = sorted(set(summary["Sucursal"]) | set(kpis["Sucursal"]))
    if not branches:
        st.info("No hay datos para el período seleccionado.")
        return
    selected = st.multiselect("Sucursales a comparar", branches, key="compare_branches",
                             help="Vacío muestra todas las sucursales con datos en el período.")
    if selected:
        summary = summary[summary["Sucursal"].isin(selected)]
        kpis = kpis[kpis["Sucursal"].isin(selected)]
    st.caption("🟢 En objetivo: 100% o más. 🟡 Cerca del objetivo: desde 90% hasta menos de 100%. 🔴 En riesgo: menos de 90%. ⚪ Sin objetivo o sin datos. Los porcentajes no tienen tope visual.")
    st.markdown("### Facturación y cumplimiento por sucursal")
    if summary.empty:
        st.info("No hay facturación de Repuestos o Servicios para esta selección.")
    else:
        view = summary.copy()
        view["Cumplimiento"] = view["Cumplimiento"].map(lambda v: "—" if pd.isna(v) else f"{v:.1%}")
        st.dataframe(view, hide_index=True, use_container_width=True,
                     column_config={c: st.column_config.NumberColumn(c, format="$ %.0f") for c in ["Facturación", "Objetivo", "Brecha"]},
                     key="compare_billing")
    st.caption("Facturación = Repuestos + Servicios, con las aperturas P&L seleccionadas. Brecha positiva: falta facturar; negativa: objetivo superado. Incluye filas con objetivo cero para conservar toda la facturación.")

    st.markdown("### Estado de cada KPI")
    chosen = st.multiselect("KPIs a mostrar", sorted(kpis["KPI"].unique()), key="compare_kpis",
                            help="Vacío muestra todos los KPIs.")
    if chosen:
        kpis = kpis[kpis["KPI"].isin(chosen)]
    if kpis.empty:
        st.info("No hay KPIs para esta selección.")
        return
    display = kpis.copy()
    display["Lectura"] = display.apply(matrix_cell, axis=1)
    matrix = display.pivot(index="Sucursal", columns="Indicador", values="Lectura").fillna("⚪ Sin datos")
    if not summary.empty:
        overview = summary.set_index("Sucursal").apply(matrix_cell, axis=1)
        matrix.insert(0, "Facturación total", overview.reindex(matrix.index).fillna("⚪ Sin datos"))
    matrix = matrix.loc[:, comparison_column_order(matrix.columns)]
    total_row = comparison_total_row(kpis, summary)
    render_pinned_kpi_matrix(matrix, total_row)
    st.caption("Total Postventa suma las sucursales mostradas. Cada columna mantiene separados KPI, apertura y unidad. Sin datos no equivale a 0%. El cumplimiento se calcula como suma del real / suma del objetivo; no se promedian porcentajes de cumplimiento.")
    with st.expander("Detalle de reales, objetivos y estados"):
        detail = kpis.drop(columns=["Indicador"]).rename(columns={"Categoria_KPI": "Apertura", "Tipo_KPI": "Unidad"}).copy()
        detail["Cumplimiento"] = detail["Cumplimiento"].map(lambda v: "—" if pd.isna(v) else f"{v:.1%}")
        st.dataframe(detail, hide_index=True, use_container_width=True, key="compare_detail")
        st.caption("Los KPIs cuya unidad es % quedan sin agregado hasta contar con una base de ponderación.")
    a, b = st.columns(2)
    with a:
        st.download_button("Descargar facturación por sucursal", summary.to_csv(index=False, sep=";", decimal=",").encode("utf-8-sig"),
                           file_name="comparativo_facturacion.csv", mime="text/csv", key="compare_export_billing")
    with b:
        export = kpis.drop(columns=["Indicador"]).copy()
        st.download_button("Descargar KPIs por sucursal", export.to_csv(index=False, sep=";", decimal=",").encode("utf-8-sig"),
                           file_name="comparativo_kpis.csv", mime="text/csv", key="compare_export_kpis")
