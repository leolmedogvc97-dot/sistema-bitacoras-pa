if st.button("Generar y Descargar 3 Bitácoras Oficiales Definitivas"):
                _ruta_plantilla = globals().get("PLANTILLA_EXCEL", "BITACORAS_OFICIALES_DEFINITIVAS.xlsx")
                if not os.path.exists(_ruta_plantilla):
                    st.error(f"Error crítico: No se encuentra la plantilla oficial. Ruta buscada: {_ruta_plantilla}")
                else:
                    try:
                        _meses_map = globals().get("MESES_MAP_UPPER", {
                            1: "ENERO", 2: "FEBRERO", 3: "MARZO", 4: "ABRIL",
                            5: "MAYO", 6: "JUNIO", 7: "JULIO", 8: "AGOSTO",
                            9: "SEPTIEMBRE", 10: "OCTUBRE", 11: "NOVIEMBRE", 12: "DICIEMBRE"
                        })
                        _registros = registros_filtrados_vista if "registros_filtrados_vista" in locals() else globals().get("registros_filtrados_vista", [])

                        wb = openpyxl.load_workbook(_ruta_plantilla)

                        # 1. BASE_DE_DATOS
                        if "BASE_DE_DATOS" in wb.sheetnames:
                            ws_b = wb["BASE_DE_DATOS"]
                            max_r_existente = max(100, ws_b.max_row)
                            for r in range(2, max_r_existente + 1):
                                for col in ['A','B','C','D','E','F','G','H','I','J','K','L','M','N','O','P','Q','R','S','T','U','V']:
                                    ws_b[f'{col}{r}'] = None

                            km_acumulado = None
                            total_recorrido = 0.0
                            total_gasto = 0.0

                            for i, reg in enumerate(_registros, start=2):
                                fecha_str = str(reg.get("FECHA COMPLETA", "")).strip()
                                fecha_dt = datetime.strptime(fecha_str, "%d/%m/%Y").date()
                                km_ini = float(reg.get("KM INICIAL / Km de Salida", 0) or 0) if km_acumulado is None else km_acumulado
                                rec = float(reg.get("RECORRIDO", 0) or 0)
                                km_fin = km_ini + rec
                                km_acumulado = km_fin
                                gasto_val = float(reg.get("GASTO COMBUSTI", 0) or 0)
                                gasto_calc = round((rec / 12.0) * 23.99, 2)

                                total_recorrido += rec
                                total_gasto += gasto_val

                                ws_b[f'A{i}'] = fecha_dt
                                ws_b[f'A{i}'].number_format = "DD/MM/YYYY"
                                ws_b[f'B{i}'] = _meses_map.get(fecha_dt.month, "")
                                ws_b[f'C{i}'] = reg.get("MUNICIPIO", "")
                                ws_b[f'D{i}'] = reg.get("POBLADO", "")
                                ws_b[f'E{i}'] = reg.get("folio CIIA", "")
                                ws_b[f'F{i}'] = reg.get("HORA DE SALIDA", "")
                                ws_b[f'G{i}'] = km_ini
                                ws_b[f'H{i}'] = rec
                                ws_b[f'I{i}'] = reg.get("HORA DE LLEGADA", "")
                                ws_b[f'J{i}'] = km_fin
                                ws_b[f'K{i}'] = gasto_calc
                                ws_b[f'L{i}'] = reg.get("Gasolina de Salida", "")
                                ws_b[f'M{i}'] = reg.get("Gasolina de Llegada", "")
                                ws_b[f'N{i}'] = gasto_val
                                ws_b[f'O{i}'] = reg.get("Oficio Numero", "")
                                ws_b[f'P{i}'] = reg.get("Oficio Fecha", "")
                                ws_b[f'Q{i}'] = reg.get("observaciones", "")
                                ws_b[f'R{i}'] = reg.get("Usuario Responsable", "")
                                ws_b[f'S{i}'] = reg.get("Áreas de Adscripción", "")
                                ws_b[f'T{i}'] = reg.get("Tipo de Vehículo", "")
                                ws_b[f'U{i}'] = reg.get("Placas", "")
                                ws_b[f'V{i}'] = reg.get("No. De Licencia", "")

                            row_tot = len(_registros) + 2
                            ws_b[f'A{row_tot}'] = "TOTALES"
                            ws_b[f'H{row_tot}'] = total_recorrido
                            ws_b[f'N{row_tot}'] = total_gasto

                        # 2. 1_RECORRIDO_Y_CONSUMO
                        if "1_RECORRIDO_Y_CONSUMO" in wb.sheetnames:
                            ws_1 = wb["1_RECORRIDO_Y_CONSUMO"]
                            if _registros:
                                primer_reg = _registros[0]
                                f_primera = datetime.strptime(str(primer_reg.get("FECHA COMPLETA", "")).strip(), "%d/%m/%Y").date()
                                ws_1['B2'] = primer_reg.get("Tipo de Vehículo", "")
                                ws_1['B4'] = primer_reg.get("Placas", "")
                                ws_1['D4'] = primer_reg.get("Áreas de Adscripción", "")
                                ws_1['F1'] = primer_reg.get("Usuario Responsable", "")
                                ws_1['F2'] = _meses_map.get(f_primera.month, "")
                                ws_1['F3'] = float(primer_reg.get("KM INICIAL / Km de Salida", 0) or 0)

                            for r in range(7, 38):
                                for col in ['A', 'B', 'C', 'D', 'E', 'F', 'G', 'H']:
                                    ws_1[f'{col}{r}'] = None

                            km_acum_1 = None
                            for idx, reg in enumerate(_registros):
                                r_1 = 7 + idx
                                if r_1 > 37:
                                    break
                                fecha_dt = datetime.strptime(str(reg.get("FECHA COMPLETA", "")).strip(), "%d/%m/%Y").date()
                                km_ini = float(reg.get("KM INICIAL / Km de Salida", 0) or 0) if km_acum_1 is None else km_acum_1
                                rec = float(reg.get("RECORRIDO", 0) or 0)
                                km_fin = km_ini + rec
                                km_acum_1 = km_fin

                                ws_1[f'A{r_1}'] = fecha_dt
                                ws_1[f'A{r_1}'].number_format = "DD/MM/YYYY"
                                ws_1[f'B{r_1}'] = reg.get("MUNICIPIO", "")
                                ws_1[f'C{r_1}'] = reg.get("POBLADO", "")
                                ws_1[f'D{r_1}'] = reg.get("folio CIIA", "")
                                ws_1[f'E{r_1}'] = km_ini
                                ws_1[f'F{r_1}'] = rec
                                ws_1[f'G{r_1}'] = km_fin
                                ws_1[f'H{r_1}'] = float(reg.get("GASTO COMBUSTI", 0) or 0)

                        # 3. 2_BITACORA_VERSA
                        if "2_BITACORA_VERSA" in wb.sheetnames:
                            ws_v = wb["2_BITACORA_VERSA"]
                            for r in range(3, 100):
                                for col in ['A','B','C','D','E','F','G','H','I','J','K','L','M','N','O','P','Q','R','S','T','U','V','W']:
                                    ws_v[f'{col}{r}'] = None

                            km_acum_v = None
                            for idx, reg in enumerate(_registros):
                                r_v = idx + 3
                                fecha_dt = datetime.strptime(str(reg.get("FECHA COMPLETA", "")).strip(), "%d/%m/%Y").date()
                                km_ini = float(reg.get("KM INICIAL / Km de Salida", 0) or 0) if km_acum_v is None else km_acum_v
                                rec = float(reg.get("RECORRIDO", 0) or 0)
                                km_fin = km_ini + rec
                                km_acum_v = km_fin

                                gas_sal = str(reg.get("Gasolina de Salida", "")).strip()
                                gas_lleg = str(reg.get("Gasolina de Llegada", "")).strip()

                                ws_v[f'A{r_v}'] = fecha_dt
                                ws_v[f'A{r_v}'].number_format = "DD/MM/YYYY"
                                ws_v[f'B{r_v}'] = reg.get("Usuario Responsable", "")
                                ws_v[f'C{r_v}'] = reg.get("Áreas de Adscripción", "")
                                ws_v[f'D{r_v}'] = reg.get("Tipo de Vehículo", "")
                                ws_v[f'E{r_v}'] = reg.get("Placas", "")
                                ws_v[f'F{r_v}'] = reg.get("Oficio Numero", "")
                                ws_v[f'G{r_v}'] = reg.get("Oficio Fecha", "")
                                ws_v[f'H{r_v}'] = reg.get("HORA DE SALIDA", "")
                                ws_v[f'I{r_v}'] = km_ini
                                ws_v[f'J{r_v}'] = "X" if gas_sal.upper() == "V" else ""
                                ws_v[f'K{r_v}'] = "X" if gas_sal == "1/4" else ""
                                ws_v[f'L{r_v}'] = "X" if gas_sal == "1/2" else ""
                                ws_v[f'M{r_v}'] = "X" if gas_sal in ["3/4", "1/1", "1"] else ""
                                ws_v[f'N{r_v}'] = reg.get("HORA DE LLEGADA", "")
                                ws_v[f'O{r_v}'] = km_fin
                                ws_v[f'P{r_v}'] = "X" if gas_lleg.upper() == "V" else ""
                                ws_v[f'Q{r_v}'] = "X" if gas_lleg == "1/4" else ""
                                ws_v[f'R{r_v}'] = "X" if gas_lleg == "1/2" else ""
                                ws_v[f'S{r_v}'] = "X" if gas_lleg in ["3/4", "1/1", "1"] else ""
                                ws_v[f'T{r_v}'] = float(reg.get("GASTO COMBUSTI", 0) or 0)
                                ws_v[f'V{r_v}'] = reg.get("No. De Licencia", "")
                                ws_v[f'W{r_v}'] = reg.get("observaciones", "")

                        # 4. 3_BITACORAS_INDIVIDUALES
                        if "3_BITACORAS_INDIVIDUALES" in wb.sheetnames:
                            ws_i = wb["3_BITACORAS_INDIVIDUALES"]
                            for r in range(1, 500):
                                for c in range(1, 10):
                                    ws_i.cell(row=r, column=c, value=None)

                            km_acum_i = None
                            for idx, reg in enumerate(_registros):
                                start_row = 1 + idx * 12
                                fecha_reg_dt = datetime.strptime(str(reg.get("FECHA COMPLETA", "")).strip(), "%d/%m/%Y").date()
                                mes_nombre_upper = _meses_map.get(fecha_reg_dt.month, "")
                                km_ini = float(reg.get("KM INICIAL / Km de Salida", 0) or 0) if km_acum_i is None else km_acum_i
                                rec = float(reg.get("RECORRIDO", 0) or 0)
                                km_fin = km_ini + rec
                                km_acum_i = km_fin

                                ws_i.cell(row=start_row, column=1, value=f"BITÁCORA {mes_nombre_upper}")
                                ws_i.cell(row=start_row+1, column=1, value="ÁREA:")
                                ws_i.cell(row=start_row+1, column=2, value=reg.get("Áreas de Adscripción", ""))
                                ws_i.cell(row=start_row+1, column=3, value="FECHA:")
                                c_fecha_i = ws_i.cell(row=start_row+1, column=4, value=fecha_reg_dt)
                                c_fecha_i.number_format = "DD/MM/YYYY"

                                ws_i.cell(row=start_row+2, column=1, value="TIPO DE VEHICULO:")
                                ws_i.cell(row=start_row+2, column=2, value=reg.get("Tipo de Vehículo", ""))
                                ws_i.cell(row=start_row+2, column=3, value="PLACAS:")
                                ws_i.cell(row=start_row+2, column=4, value=reg.get("Placas", ""))

                                ws_i.cell(row=start_row+3, column=1, value="USUARIO:")
                                ws_i.cell(row=start_row+3, column=2, value=reg.get("Usuario Responsable", ""))
                                ws_i.cell(row=start_row+3, column=3, value="No. LICENCIA:")
                                ws_i.cell(row=start_row+3, column=4, value=reg.get("No. De Licencia", ""))

                                ws_i.cell(row=start_row+4, column=1, value="HORA DE SALIDA:")
                                ws_i.cell(row=start_row+4, column=2, value=reg.get("HORA DE SALIDA", ""))
                                ws_i.cell(row=start_row+4, column=3, value="OFICIO:")
                                ws_i.cell(row=start_row+4, column=4, value=reg.get("Oficio Numero", ""))

                                ws_i.cell(row=start_row+5, column=1, value="GASOLINA:")
                                ws_i.cell(row=start_row+5, column=2, value=f"Salida: {reg.get('Gasolina de Salida', '')}")
                                ws_i.cell(row=start_row+5, column=3, value="KM DE SALIDA:")
                                ws_i.cell(row=start_row+5, column=4, value=km_ini)

                                ws_i.cell(row=start_row+6, column=1, value="HORA DE LLEGADA:")
                                ws_i.cell(row=start_row+6, column=2, value=reg.get("HORA DE LLEGADA", ""))
                                ws_i.cell(row=start_row+6, column=3, value="KM DE LLEGADA:")
                                ws_i.cell(row=start_row+6, column=4, value=km_fin)

                                ws_i.cell(row=start_row+7, column=1, value="GASOLINA:")
                                ws_i.cell(row=start_row+7, column=2, value=f"Llegada: {reg.get('Gasolina de Llegada', '')}")
                                ws_i.cell(row=start_row+7, column=3, value=float(reg.get("GASTO COMBUSTI", 0) or 0))

                                ws_i.cell(row=start_row+8, column=1, value="MUNICIPIO:")
                                ws_i.cell(row=start_row+8, column=2, value=reg.get("MUNICIPIO", ""))
                                ws_i.cell(row=start_row+8, column=3, value="POBLADO:")
                                ws_i.cell(row=start_row+8, column=4, value=reg.get("POBLADO", ""))

                                ws_i.cell(row=start_row+9, column=1, value="OBSERVACIONES:")
                                ws_i.cell(row=start_row+9, column=2, value=reg.get("observaciones", ""))

                        output = io.BytesIO()
                        wb.save(output)
                        output.seek(0)

                        if callable(globals().get("registrar_auditoria")):
                            globals()["registrar_auditoria"]("GENERAR BITACORAS", "Generación nativa completa exitosa")

                        st.success("¡Las 3 bitácoras oficiales se generaron y llenaron correctamente!")
                        st.download_button(
                            label="Descargar Archivo Oficial Definitivo",
                            data=output,
                            file_name="BITACORAS_OFICIALES_DEFINITIVAS.xlsx",
                            mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet"
                        )
                    except Exception as e:
                        st.error(f"Error crítico al procesar la plantilla Excel: {e}")
