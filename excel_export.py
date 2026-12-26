from io import BytesIO
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill


def _pct(parte, total):
    return (float(parte) / float(total)) if total and float(total) > 0 else 0.0


def generar_excel_financiero(
    *,
    usuario_nombre,
    periodo,
    mes,
    anio,
    incluir_remanente,
    remanente_monto,
    movimientos,
    presupuestos,
    deudas_detalladas,
    abonos,
    cuentas_ahorro,
    metas_ahorro,
):
    ingresos = [m for m in movimientos if m.tipo == 'Ingreso']
    gastos = [m for m in movimientos if m.tipo == 'Gasto']

    total_ingresos = sum(float(m.monto or 0.0) for m in ingresos)
    total_gastos = sum(float(m.monto or 0.0) for m in gastos)
    remanente_aplicado = float(remanente_monto or 0.0) if (periodo == 'mensual' and incluir_remanente) else 0.0
    saldo_neto = total_ingresos - total_gastos + remanente_aplicado

    total_deuda_inicial = sum(float(d['monto_inicial'] or 0.0) for d in deudas_detalladas)
    total_abonos_deuda = sum(float(d['total_abonos'] or 0.0) for d in deudas_detalladas)
    total_deuda_pendiente = sum(float(d['saldo_pendiente'] or 0.0) for d in deudas_detalladas)

    total_cuentas = sum(float(c.saldo_actual or 0.0) for c in cuentas_ahorro)
    total_metas_actual = sum(float(mt.monto_actual or 0.0) for mt in metas_ahorro)
    total_metas_objetivo = sum(float(mt.monto_objetivo or 0.0) for mt in metas_ahorro)

    wb = Workbook()
    header_fill = PatternFill('solid', fgColor='0D2E2B')
    header_font = Font(color='FFFFFF', bold=True)
    total_fill = PatternFill('solid', fgColor='F1F5F9')
    total_font = Font(bold=True)

    def style_header(ws, row_idx=1):
        for cell in ws[row_idx]:
            cell.fill = header_fill
            cell.font = header_font

    def style_total_row(ws, row_idx):
        for cell in ws[row_idx]:
            cell.fill = total_fill
            cell.font = total_font

    # 1. Indicadores
    ws_ind = wb.active
    ws_ind.title = 'Indicadores'
    ws_ind.append(['Indicador', 'Valor', 'Referencia'])
    style_header(ws_ind)

    etiqueta_periodo = f'Anual {anio}' if periodo == 'anual' else f'{mes} {anio}'
    tasa_ahorro_flujo = (saldo_neto / total_ingresos) if total_ingresos > 0 else 0.0

    indicadores_rows = [
        ('Usuario', usuario_nombre, 'Cuenta autenticada'),
        ('Periodo', etiqueta_periodo, periodo.capitalize()),
        ('Total Ingresos', total_ingresos, 'Moneda'),
        ('Total Gastos', total_gastos, 'Moneda'),
        ('Remanente Incluido', remanente_aplicado, 'Solo mensual si activo'),
        ('Saldo Neto', saldo_neto, 'Moneda'),
        ('Ratio Saldo / Ingresos', tasa_ahorro_flujo, 'Porcentaje'),
        ('Deuda Inicial Total', total_deuda_inicial, 'Moneda'),
        ('Total Abonado a Deudas', total_abonos_deuda, 'Moneda'),
        ('Deuda Pendiente Total', total_deuda_pendiente, 'Moneda'),
        ('Total Ahorrado (Cuentas)', total_cuentas, 'Moneda'),
        ('Total Destinado a Metas', total_metas_actual, 'Moneda'),
        ('Objetivo Total de Metas', total_metas_objetivo, 'Moneda'),
        ('Avance Global de Metas', _pct(total_metas_actual, total_metas_objetivo), 'Porcentaje'),
    ]
    for fila in indicadores_rows:
        ws_ind.append(list(fila))

    # 2. Ingresos
    ws_ing = wb.create_sheet('Ingresos')
    ws_ing.append(['Fecha', 'Mes/Año', 'Concepto', 'Categoría', 'Método', 'Monto'])
    style_header(ws_ing)
    for m in ingresos:
        ws_ing.append([
            m.fecha,
            f'{m.mes} {m.anio}',
            m.concepto or 'Sin concepto',
            m.categoria or 'Sin categoría',
            m.metodo or 'Efectivo',
            float(m.monto or 0.0),
        ])
    ws_ing.append(['TOTAL', '', '', '', '', total_ingresos])
    style_total_row(ws_ing, ws_ing.max_row)

    # 3. Gastos
    ws_gas = wb.create_sheet('Gastos')
    ws_gas.append(['Fecha', 'Mes/Año', 'Concepto', 'Presupuesto', 'Método', 'Monto'])
    style_header(ws_gas)
    for m in gastos:
        ws_gas.append([
            m.fecha,
            f'{m.mes} {m.anio}',
            m.concepto or 'Sin concepto',
            m.categoria or 'General / Sin categoría',
            m.metodo or 'Efectivo',
            float(m.monto or 0.0),
        ])
    ws_gas.append(['TOTAL', '', '', '', '', total_gastos])
    style_total_row(ws_gas, ws_gas.max_row)

    # 4. Presupuestos (deduplicando subpresupuestos en el total principal)
    ws_pre = wb.create_sheet('Presupuestos')
    ws_pre.append(['Tipo', 'Periodo', 'Presupuesto', 'Límite', 'Gastado', 'Saldo Disponible', '% Uso'])
    style_header(ws_pre)

    gastos_por_cat = {}
    for g in gastos:
        cat = g.categoria or 'General / Sin categoría'
        gastos_por_cat[cat] = gastos_por_cat.get(cat, 0.0) + float(g.monto or 0.0)

    pres_by_id = {p.id: p for p in presupuestos}
    padres = [p for p in presupuestos if p.parent_id is None]
    hijos_por_padre = {}
    for p in presupuestos:
        if p.parent_id is not None:
            hijos_por_padre.setdefault(p.parent_id, []).append(p)

    total_lim_principales = 0.0
    total_gas_principales = 0.0

    for p in padres:
        hijos = hijos_por_padre.get(p.id, [])
        gastado_hijos = sum(gastos_por_cat.get(h.categoria, 0.0) for h in hijos)
        gastado_total = gastos_por_cat.get(p.categoria, 0.0) + gastado_hijos
        limite_p = float(p.limite or 0.0)
        saldo_p = limite_p - gastado_total

        ws_pre.append([
            'Principal',
            f'{p.mes} {p.anio}',
            p.categoria,
            limite_p,
            gastado_total,
            saldo_p,
            _pct(gastado_total, limite_p),
        ])
        total_lim_principales += limite_p
        total_gas_principales += gastado_total

        for h in hijos:
            lim_h = float(h.limite or 0.0)
            gas_h = gastos_por_cat.get(h.categoria, 0.0)
            ws_pre.append([
                'Subpresupuesto',
                f'{h.mes} {h.anio}',
                f'↳ {h.categoria}',
                lim_h,
                gas_h,
                lim_h - gas_h,
                _pct(gas_h, lim_h),
            ])

    # Subpresupuestos huérfanos (si el padre no está en el filtro)
    for p in presupuestos:
        if p.parent_id is not None and p.parent_id not in pres_by_id:
            lim_h = float(p.limite or 0.0)
            gas_h = gastos_por_cat.get(p.categoria, 0.0)
            ws_pre.append([
                'Subpresupuesto',
                f'{p.mes} {p.anio}',
                f'↳ {p.categoria}',
                lim_h,
                gas_h,
                lim_h - gas_h,
                _pct(gas_h, lim_h),
            ])

    ws_pre.append([
        'TOTAL (Principales)',
        etiqueta_periodo,
        '',
        total_lim_principales,
        total_gas_principales,
        total_lim_principales - total_gas_principales,
        _pct(total_gas_principales, total_lim_principales),
    ])
    style_total_row(ws_pre, ws_pre.max_row)

    # 5. Desglose Graficos (equivalente numérico de gráficos)
    ws_gra = wb.create_sheet('Desglose Graficos')
    ws_gra.append(['Ingresos por Categoría', 'Monto', '% del Total Ingresos'])
    style_header(ws_gra, 1)

    ing_por_cat = {}
    for m in ingresos:
        cat = m.categoria or 'Sin categoría'
        ing_por_cat[cat] = ing_por_cat.get(cat, 0.0) + float(m.monto or 0.0)

    for cat, monto in sorted(ing_por_cat.items(), key=lambda x: -x[1]):
        ws_gra.append([cat, monto, _pct(monto, total_ingresos)])
    ws_gra.append(['TOTAL INGRESOS', total_ingresos, 1.0 if total_ingresos > 0 else 0.0])
    style_total_row(ws_gra, ws_gra.max_row)

    fila_gastos = ws_gra.max_row + 2
    ws_gra.append(['Gastos por Presupuesto', 'Monto', '% del Total Gastos'])
    style_header(ws_gra, fila_gastos)
    for cat, monto in sorted(gastos_por_cat.items(), key=lambda x: -x[1]):
        ws_gra.append([cat, monto, _pct(monto, total_gastos)])
    ws_gra.append(['TOTAL GASTOS', total_gastos, 1.0 if total_gastos > 0 else 0.0])
    style_total_row(ws_gra, ws_gra.max_row)

    # 6. Deudas y Abonos
    ws_deu = wb.create_sheet('Deudas y Abonos')
    ws_deu.append(['Descripción / Deuda', 'Monto Inicial', 'Total Abonado', 'Saldo Pendiente'])
    style_header(ws_deu, 1)
    for d in deudas_detalladas:
        ws_deu.append([
            d['descripcion'],
            float(d['monto_inicial'] or 0.0),
            float(d['total_abonos'] or 0.0),
            float(d['saldo_pendiente'] or 0.0),
        ])
    ws_deu.append(['TOTAL DEUDAS', total_deuda_inicial, total_abonos_deuda, total_deuda_pendiente])
    style_total_row(ws_deu, ws_deu.max_row)

    fila_ab = ws_deu.max_row + 2
    ws_deu.append(['ID Deuda', 'Fecha Abono', 'Monto Abonado'])
    style_header(ws_deu, fila_ab)
    for ab in abonos:
        ws_deu.append([ab.deuda_id, ab.fecha, float(ab.monto or 0.0)])

    # 7. Ahorros
    ws_aho = wb.create_sheet('Ahorros')
    ws_aho.append(['Cuenta de Ahorro', 'Saldo Actual'])
    style_header(ws_aho, 1)
    for c in cuentas_ahorro:
        ws_aho.append([c.nombre_cuenta, float(c.saldo_actual or 0.0)])
    ws_aho.append(['TOTAL CUENTAS', total_cuentas])
    style_total_row(ws_aho, ws_aho.max_row)

    fila_met = ws_aho.max_row + 2
    ws_aho.append(['Meta de Ahorro', 'Monto Actual', 'Monto Objetivo', '% Avance', 'Fecha Límite'])
    style_header(ws_aho, fila_met)
    for mt in metas_ahorro:
        actual = float(mt.monto_actual or 0.0)
        objetivo = float(mt.monto_objetivo or 0.0)
        ws_aho.append([mt.nombre_meta, actual, objetivo, _pct(actual, objetivo), mt.fecha_limite or ''])

    # Formatos numéricos y ajuste suave de ancho
    for ws in wb.worksheets:
        for col in ws.columns:
            col_letter = col[0].column_letter
            max_len = max(len(str(c.value if c.value is not None else '')) for c in col)
            ws.column_dimensions[col_letter].width = min(max(max_len + 4, 14), 42)
            for cell in col:
                if cell.row == 1:
                    continue
                val = cell.value
                if isinstance(val, float):
                    header_txt = str(ws[f'{col_letter}1'].value or '').lower()
                    es_pct = ('%' in header_txt) or ('ratio' in str(ws[f'A{cell.row}'].value or '').lower()) or ('avance' in str(ws[f'A{cell.row}'].value or '').lower())
                    if ws.title == 'Desglose Graficos' and col_letter == 'C':
                        es_pct = True
                    cell.number_format = '0.0%' if es_pct else '$#,##0.00'

    buf = BytesIO()
    wb.save(buf)
    buf.seek(0)

    sufijo = f'{anio}' if periodo == 'anual' else f'{mes}_{anio}'
    filename = f'kumalia_{periodo}_{sufijo}.xlsx'
    return buf, filename