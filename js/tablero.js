// =========================================================================
// MÓDULO TABLERO: Evaluación ICI/ICG, gráficos y exportación Excel
// =========================================================================
        function exportarEvaluacionExcel() {
            if (typeof XLSX === 'undefined') {
                mostrarToast('La librería SheetJS (XLSX) no está cargada.', 'error');
                return;
            }

            const tabla = document.querySelector('#modulo-tablero table.tabla-sunass');
            if (!tabla) {
                mostrarToast('No se encontró la tabla de resultados para exportar.', 'warning');
                return;
            }

            const thead = tabla.querySelector('thead');
            const tbody = tabla.querySelector('tbody');
            if (!thead || !tbody) {
                mostrarToast('No hay filas de resultados para exportar.', 'warning');
                return;
            }

            // Metadatos del contexto actual
            const selEps = document.getElementById('filtro-eps');
            let nombreEps = 'EPS';
            if (selEps && selEps.selectedOptions && selEps.selectedOptions[0]) {
                nombreEps = selEps.selectedOptions[0].text.trim();
            } else if (selEps && selEps.value) {
                nombreEps = selEps.value;
            }
            const codEps = normalizarCodigoEps(nombreEps);
            const periodo = document.getElementById('filtro-periodo')?.value || 'PR';
            const etapaActual = (typeof etapaSeleccionadaGlobal !== 'undefined' ? etapaSeleccionadaGlobal : 'RESULTADO_ACTUAL').replace(/_/g, ' ');
            const quinquenio = (document.getElementById('card-eps-quinquenio-badge')?.textContent || '').trim();
            const region = (document.getElementById('card-eps-region')?.textContent || '').trim();
            const tamano = (document.getElementById('card-eps-tamano')?.textContent || '').trim();
            const servEl = document.getElementById('filtro-servicio-tablero');
            const servicio = (codEps === '026' || codEps === '028') && servEl ? servEl.value : '';
            const fecha = new Date().toISOString().slice(0, 10);

            const limpiarTextoTh = (el) => {
                const raw = (el.innerHTML !== undefined ? el.innerHTML : (el.textContent || ''));
                return raw
                    .replace(/<br\s*\/?>/gi, ' ')
                    .replace(/<[^>]+>/g, '')
                    .replace(/&nbsp;/gi, ' ')
                    .replace(/\s+/g, ' ')
                    .trim();
            };

            const parsearCeldaNum = (txt) => {
                const s = String(txt || '').trim();
                if (!s || s === '-' || s === '—') return { tipo: 'texto', val: s || '-' };
                const limpio = s.replace(/,/g, '');
                if (/^-?\d+(\.\d+)?$/.test(limpio)) {
                    return {
                        tipo: 'num',
                        val: parseFloat(limpio),
                        tieneDec: limpio.includes('.')
                    };
                }
                return { tipo: 'texto', val: s };
            };

            // 1. Reconstruir cabecera real (2 filas) respetando rowspan/colspan
            const headerRowsDom = Array.from(thead.querySelectorAll('tr'));
            const occupied = [];
            const headerMatrix = [];
            const headerMerges = [];
            let totalCols = 0;

            headerRowsDom.forEach((tr, rIdx) => {
                if (!occupied[rIdx]) occupied[rIdx] = [];
                if (!headerMatrix[rIdx]) headerMatrix[rIdx] = [];
                let cIdx = 0;
                Array.from(tr.querySelectorAll('th')).forEach(th => {
                    while (occupied[rIdx][cIdx]) cIdx++;
                    const rs = parseInt(th.getAttribute('rowspan') || '1', 10) || 1;
                    const cs = parseInt(th.getAttribute('colspan') || '1', 10) || 1;
                    const texto = limpiarTextoTh(th);
                    const cls = th.className || '';
                    const esPt = cls.includes('text-amber-200') || /^PT\s*\d+/i.test(texto);
                    const esOscuro = cls.includes('bg-[#001833]');

                    for (let dr = 0; dr < rs; dr++) {
                        if (!occupied[rIdx + dr]) occupied[rIdx + dr] = [];
                        if (!headerMatrix[rIdx + dr]) headerMatrix[rIdx + dr] = [];
                        for (let dc = 0; dc < cs; dc++) {
                            occupied[rIdx + dr][cIdx + dc] = true;
                            headerMatrix[rIdx + dr][cIdx + dc] = {
                                texto: (dr === 0 && dc === 0) ? texto : '',
                                esPt,
                                esOscuro,
                                esGrupo: rIdx === 0 && cs > 1,
                                esSub: rIdx > 0
                            };
                        }
                    }
                    if (rs > 1 || cs > 1) {
                        headerMerges.push({
                            s: { r: rIdx, c: cIdx },
                            e: { r: rIdx + rs - 1, c: cIdx + cs - 1 }
                        });
                    }
                    cIdx += cs;
                    if (cIdx > totalCols) totalCols = cIdx;
                });
            });

            if (totalCols === 0) totalCols = 1;

            // 2. Construir filas de la hoja (Banner, Subtítulo, Separador, Cabeceras, Cuerpo, Leyenda)
            const aoa = [];
            const filaBanner = new Array(totalCols).fill('');
            filaBanner[0] = 'SUNASS — RESULTADOS DEL CUMPLIMIENTO DE METAS DE GESTIÓN';
            aoa.push(filaBanner);

            const partesSub = [`EPS: ${nombreEps}`, `Periodo: ${periodo}${(quinquenio && quinquenio !== '-') ? ` (${quinquenio})` : ''}`, `Etapa: ${etapaActual}`];
            if (servicio) partesSub.push(`Servicio: ${servicio}`);
            if (region && region !== '-') partesSub.push(`Región: ${region}`);
            if (tamano && tamano !== '-') partesSub.push(`Tamaño: ${tamano}`);
            const filaSub = new Array(totalCols).fill('');
            filaSub[0] = partesSub.join('  |  ');
            aoa.push(filaSub);

            aoa.push(new Array(totalCols).fill('')); // Fila 2 separadora

            const OFFSET_HEAD = 3;
            for (let r = 0; r < headerMatrix.length; r++) {
                const rowArr = new Array(totalCols).fill('');
                for (let c = 0; c < totalCols; c++) {
                    rowArr[c] = headerMatrix[r][c] ? headerMatrix[r][c].texto : '';
                }
                aoa.push(rowArr);
            }

            const OFFSET_BODY = OFFSET_HEAD + headerMatrix.length;
            const bodyRowsDom = Array.from(tbody.querySelectorAll('tr'));
            const bodyMeta = [];

            bodyRowsDom.forEach(tr => {
                const trCls = tr.className || '';
                const esIcg = trCls.includes('icg-row');
                const esLocalidad = trCls.includes('bg-slate-50') && !esIcg;
                const tds = Array.from(tr.querySelectorAll('td'));
                const rowArr = new Array(totalCols).fill('');
                const cellStylesMeta = [];

                let c = 0;
                tds.forEach(td => {
                    const cs = parseInt(td.getAttribute('colspan') || '1', 10) || 1;
                    const tdCls = td.className || '';
                    const texto = (td.textContent || '').replace(/\s+/g, ' ').trim();
                    const parsed = parsearCeldaNum(texto);
                    rowArr[c] = (c === 1) ? texto : (parsed.tipo === 'num' ? parsed.val : texto);
                    cellStylesMeta[c] = {
                        tdCls,
                        parsed,
                        esColspan: cs > 1
                    };
                    c += cs;
                });

                aoa.push(rowArr);
                bodyMeta.push({
                    esIcg,
                    esLocalidad,
                    descLen: (rowArr[1] || '').toString().length,
                    cellStylesMeta
                });
            });

            // Fila vacía + leyenda de semáforo
            const rEspacioLey = aoa.length;
            aoa.push(new Array(totalCols).fill(''));
            const rLeyIci = aoa.length;
            const filaLeyIci = new Array(totalCols).fill('');
            filaLeyIci[0] = 'ICI:';
            if (totalCols > 1) filaLeyIci[1] = 'Verde = 100% (Cumple)   |   Amarillo = 80% - 99% (Parcial)   |   Rojo < 80% (Incumple)';
            aoa.push(filaLeyIci);

            const rLeyIcg = aoa.length;
            const filaLeyIcg = new Array(totalCols).fill('');
            filaLeyIcg[0] = 'ICG:';
            if (totalCols > 1) filaLeyIcg[1] = 'Verde = 100% (Cumple)   |   Amarillo = 85% - 99% (Parcial)   |   Rojo < 85% (Pasible de sanción)';
            aoa.push(filaLeyIcg);

            const ws = XLSX.utils.aoa_to_sheet(aoa);

            // 3. Combinaciones de celdas (Banner, Subtítulo, Cabecera agrupada, Leyenda)
            const merges = [
                { s: { r: 0, c: 0 }, e: { r: 0, c: totalCols - 1 } },
                { s: { r: 1, c: 0 }, e: { r: 1, c: totalCols - 1 } }
            ];
            headerMerges.forEach(m => {
                merges.push({
                    s: { r: m.s.r + OFFSET_HEAD, c: m.s.c },
                    e: { r: m.e.r + OFFSET_HEAD, c: m.e.c }
                });
            });
            if (totalCols > 2) {
                merges.push({ s: { r: rLeyIci, c: 1 }, e: { r: rLeyIci, c: totalCols - 1 } });
                merges.push({ s: { r: rLeyIcg, c: 1 }, e: { r: rLeyIcg, c: totalCols - 1 } });
            }
            ws['!merges'] = merges;

            // 4. Paleta de bordes y estilos
            const bCuerpo = { style: 'thin', color: { rgb: 'CBD5E1' } };
            const bordesCuerpo = { top: bCuerpo, bottom: bCuerpo, left: bCuerpo, right: bCuerpo };
            const bHead = { style: 'thin', color: { rgb: '1A4C80' } };
            const bOscuro = { style: 'medium', color: { rgb: '001833' } };
            const bBlanco = { style: 'thin', color: { rgb: 'FFFFFF' } };
            const bordesBlanco = { top: bBlanco, bottom: bBlanco, left: bBlanco, right: bBlanco };

            const ensureCell = (r, c) => {
                const ref = XLSX.utils.encode_cell({ r, c });
                if (!ws[ref]) ws[ref] = { t: 's', v: '' };
                return ws[ref];
            };

            // Estilos Fila 0 (Banner) y Fila 1 (Subtítulo)
            for (let c = 0; c < totalCols; c++) {
                const c0 = ensureCell(0, c);
                c0.s = {
                    font: { name: 'Calibri', sz: 13, bold: true, color: { rgb: 'FFFFFF' } },
                    fill: { fgColor: { rgb: '002244' } },
                    alignment: { horizontal: 'center', vertical: 'center', wrapText: false }
                };
                const c1 = ensureCell(1, c);
                c1.s = {
                    font: { name: 'Calibri', sz: 10, bold: true, color: { rgb: '003366' } },
                    fill: { fgColor: { rgb: 'EBF3FA' } },
                    alignment: { horizontal: 'center', vertical: 'center', wrapText: true },
                    border: { bottom: { style: 'thin', color: { rgb: '93C5FD' } } }
                };
            }

            // Estilos Cabecera agrupada (Filas 3 y 4)
            for (let hr = 0; hr < headerMatrix.length; hr++) {
                const r = OFFSET_HEAD + hr;
                const esUltimaFilaHead = hr === headerMatrix.length - 1;
                for (let c = 0; c < totalCols; c++) {
                    const hm = headerMatrix[hr][c] || {};
                    const cell = ensureCell(r, c);
                    let fg = '003366';
                    if (hm.esOscuro || hm.esPt) fg = '001833';
                    else if (hm.esSub) fg = '002244';
                    else if (hm.esGrupo && hm.texto && hm.texto.toLowerCase().includes('obtenido')) fg = '002B5C';

                    cell.s = {
                        font: {
                            name: 'Calibri',
                            sz: hr === 0 ? 10 : 9,
                            bold: true,
                            color: { rgb: hm.esPt ? 'FDE68A' : 'FFFFFF' }
                        },
                        fill: { fgColor: { rgb: fg } },
                        alignment: { horizontal: 'center', vertical: 'center', wrapText: true },
                        border: {
                            top: bHead,
                            left: bHead,
                            right: bHead,
                            bottom: esUltimaFilaHead ? bOscuro : bHead
                        }
                    };
                }
            }

            // Estilos Filas del Cuerpo (Metas EPS, Localidades y Fila ICG)
            const colAnchoMax = new Array(totalCols).fill(0);
            for (let c = 0; c < totalCols; c++) {
                const txtSub = headerMatrix[headerMatrix.length - 1]?.[c]?.texto || '';
                colAnchoMax[c] = txtSub.length;
            }

            bodyMeta.forEach((meta, i) => {
                const r = OFFSET_BODY + i;
                for (let c = 0; c < totalCols; c++) {
                    const cell = ensureCell(r, c);
                    const cm = meta.cellStylesMeta[c] || { tdCls: '', parsed: { tipo: 'texto', val: '' } };
                    const cls = cm.tdCls || '';

                    // Actualizar longitud máxima para columnas numéricas (sin contar N°, Desc, Unidad)
                    if (c >= 3 && cell.v !== undefined && cell.v !== null) {
                        const sLen = String(cell.v).length + (cm.parsed?.tieneDec ? 1 : 0);
                        if (sLen > colAnchoMax[c]) colAnchoMax[c] = sLen;
                    }

                    const esVerde = cls.includes('ici-green');
                    const esAmarillo = cls.includes('ici-yellow');
                    const esRojo = cls.includes('ici-red');
                    const esAcum = cls.includes('bg-blue-50');
                    const esBase = c === 3 && !meta.esIcg;

                    let bg = meta.esIcg ? '002244' : (meta.esLocalidad ? 'F8FAFC' : 'FFFFFF');
                    let fontColor = meta.esIcg ? 'FFFFFF' : (meta.esLocalidad ? '475569' : '0F172A');
                    let isBold = meta.esIcg || c === 0 || (c === 1 && !meta.esLocalidad);
                    let border = meta.esIcg
                        ? { top: bOscuro, bottom: bOscuro, left: bHead, right: bHead }
                        : bordesCuerpo;

                    if (esVerde) {
                        bg = '059669';
                        fontColor = 'FFFFFF';
                        isBold = true;
                        if (meta.esIcg) border = bordesBlanco;
                    } else if (esAmarillo) {
                        bg = 'FACC15';
                        fontColor = '1E293B';
                        isBold = true;
                        if (meta.esIcg) border = bordesBlanco;
                    } else if (esRojo) {
                        bg = 'DC2626';
                        fontColor = 'FFFFFF';
                        isBold = true;
                        if (meta.esIcg) border = bordesBlanco;
                    } else if (esAcum && !meta.esIcg) {
                        bg = 'EFF6FF';
                        fontColor = '1E3A8A';
                        isBold = true;
                    } else if (esBase) {
                        bg = 'F1F5F9';
                        fontColor = '334155';
                    } else if (!meta.esIcg && c === 0) {
                        fontColor = '64748B';
                    } else if (!meta.esIcg && c === 2) {
                        fontColor = '64748B';
                    } else if (meta.esIcg && c === 2) {
                        fontColor = 'BFDBFE';
                    }

                    const align = {
                        horizontal: c === 1 ? 'left' : 'center',
                        vertical: 'center',
                        wrapText: c === 1
                    };
                    if (c === 1 && meta.esLocalidad) {
                        align.indent = 2;
                    }

                    cell.s = {
                        font: {
                            name: 'Calibri',
                            sz: meta.esIcg ? 10 : 9.5,
                            bold: isBold,
                            italic: c === 1 && meta.esLocalidad,
                            color: { rgb: fontColor }
                        },
                        fill: { fgColor: { rgb: bg } },
                        alignment: align,
                        border
                    };

                    if (cm.parsed && cm.parsed.tipo === 'num') {
                        cell.t = 'n';
                        cell.v = cm.parsed.val;
                        cell.z = cm.parsed.tieneDec ? '#,##0.00' : '#,##0';
                    }
                }
            });

            // Estilos Leyenda de Semáforo al pie
            [
                { r: rLeyIci, fgLbl: '003366' },
                { r: rLeyIcg, fgLbl: '002244' }
            ].forEach(({ r, fgLbl }) => {
                const cLbl = ensureCell(r, 0);
                cLbl.s = {
                    font: { name: 'Calibri', sz: 9, bold: true, color: { rgb: 'FFFFFF' } },
                    fill: { fgColor: { rgb: fgLbl } },
                    alignment: { horizontal: 'center', vertical: 'center' },
                    border: bordesCuerpo
                };
                for (let c = 1; c < totalCols; c++) {
                    const cTxt = ensureCell(r, c);
                    cTxt.s = {
                        font: { name: 'Calibri', sz: 9, bold: false, color: { rgb: '334155' } },
                        fill: { fgColor: { rgb: 'F8FAFC' } },
                        alignment: { horizontal: 'left', vertical: 'center' },
                        border: bordesCuerpo
                    };
                }
            });

            // 5. Anchos de columna y alturas de fila ajustadas
            ws['!cols'] = new Array(totalCols).fill(null).map((_, c) => {
                if (c === 0) return { wch: 6 };
                if (c === 1) return { wch: 52 };
                if (c === 2) return { wch: 13 };
                return { wch: Math.min(Math.max(colAnchoMax[c] + 3, 10), 14) };
            });

            const rowsHeights = [];
            rowsHeights[0] = { hpt: 28 }; // Banner
            rowsHeights[1] = { hpt: 20 }; // Subtítulo
            rowsHeights[2] = { hpt: 8 };  // Separador
            for (let hr = 0; hr < headerMatrix.length; hr++) {
                rowsHeights[OFFSET_HEAD + hr] = { hpt: 24 };
            }
            bodyMeta.forEach((meta, i) => {
                const charsPorLinea = meta.esLocalidad ? 42 : 46;
                const lineas = Math.max(1, Math.ceil((meta.descLen || 1) / charsPorLinea));
                const h = meta.esIcg ? Math.max(24, lineas * 15 + 8) : Math.max(21, lineas * 15 + 7);
                rowsHeights[OFFSET_BODY + i] = { hpt: h };
            });
            rowsHeights[rEspacioLey] = { hpt: 8 };
            rowsHeights[rLeyIci] = { hpt: 18 };
            rowsHeights[rLeyIcg] = { hpt: 18 };
            ws['!rows'] = rowsHeights;

            // Crear el libro de trabajo y adjuntar la hoja
            const wb = XLSX.utils.book_new();
            const nombreHoja = (periodo + ' - ' + etapaActual).slice(0, 31).replace(/[\\/?*[\]]/g, '');
            XLSX.utils.book_append_sheet(wb, ws, nombreHoja || 'Cumplimiento Metas');

            const epsLimpia = nombreEps.replace(/[^a-zA-Z0-9áéíóúÁÉÍÓÚñÑ_ -]/g, '').trim().replace(/\s+/g, '_');
            const periodoLimpio = periodo.replace(/\s+/g, '_');
            const etapaLimpia = etapaActual.replace(/\s+/g, '_');
            const nombreArchivo = `SUNASS_Cumplimiento_Metas_${epsLimpia}_${periodoLimpio}_${etapaLimpia}_${fecha}.xlsx`;

            XLSX.writeFile(wb, nombreArchivo);
            if (typeof mostrarToast === 'function') mostrarToast('Evaluación exportada a Excel con formato.', 'success');
        }


        function llenarFiltrosTablero() {
            const selectEps = document.getElementById('filtro-eps');
            const selectPeriodo = document.getElementById('filtro-periodo');
            
            // Construir lista única de EPS formateada como "Código. Nombre"
            const mapEps = new Map();
            db_global.forEach(item => {
                const rawCod = String(item.Cod_EP || '').trim();
                let nombre = String(item.Nombre_EPS || '').trim();
                if (!rawCod || !nombre) return;

                const codPadded = normalizarCodigoEps(rawCod);
                if (codPadded === '008') {
                    nombre = 'UE AGUA TUMBES';
                }
                const numCod = parseInt(codPadded, 10);
                const etiqueta = `${codPadded}. ${nombre}`;

                if (!mapEps.has(codPadded)) {
                    mapEps.set(codPadded, {
                        cod: codPadded,
                        codPadded: codPadded,
                        num: isNaN(numCod) ? 9999 : numCod,
                        nombre: nombre,
                        etiqueta: etiqueta
                    });
                }
            });

            // Lista ordenada en función creciente a sus códigos de EP (001, 002, 003...)
            const epsOrdenadasCodigo = Array.from(mapEps.values()).sort((a, b) => a.num - b.num);

            selectEps.innerHTML = epsOrdenadasCodigo.map(eps => `<option value="${eps.etiqueta}">${eps.etiqueta}</option>`).join('');

            const updateSubFilters = () => {
                const codEps = normalizarCodigoEps(selectEps.value);
                const contServTablero = document.getElementById('contenedor-filtro-servicio-tablero');
                const selectServTablero = document.getElementById('filtro-servicio-tablero');

                let tipoServicio = 'Agua y Saneamiento';
                if (codEps === '026' || codEps === '028') {
                    if (contServTablero) {
                        if (moduloActual === 'tablero') {
                            contServTablero.classList.remove('hidden');
                        } else {
                            contServTablero.classList.add('hidden');
                        }
                    }
                    tipoServicio = selectServTablero ? selectServTablero.value : 'Agua y Saneamiento';
                } else {
                    if (contServTablero) contServTablero.classList.add('hidden');
                    if (selectServTablero) selectServTablero.value = 'Agua y Saneamiento';
                }

                const datosEps = db_global.filter(item => 
                    normalizarCodigoEps(item.Cod_EP) === codEps &&
                    ((codEps === '026' || codEps === '028') ? ((item.Tipo_Servicio || 'Agua y Saneamiento') === tipoServicio) : true)
                );

                const ordenRomanos = ['V PR', 'IV PR', 'III PR', 'II PR', 'I PR'];
                const periodos = [...new Set(datosEps.map(item => item.Periodo_Regulatorio))].sort((a, b) => {
                    const idxA = ordenRomanos.indexOf(a);
                    const idxB = ordenRomanos.indexOf(b);
                    return (idxA !== -1 ? idxA : 99) - (idxB !== -1 ? idxB : 99);
                });
                selectPeriodo.innerHTML = periodos.map(p => `<option value="${p}">${p}</option>`).join('');

                actualizarBotonesEtapa();
                renderizarTablero();
            };

            // 1. DROPDOWN EPS PARA TABLERO DE EVALUACIÓN (Selección simple)
            const opcionesTablero = epsOrdenadasCodigo.map(eps => ({
                value: eps.etiqueta,
                label: eps.etiqueta,
                searchText: `${eps.codPadded} ${eps.nombre}`
            }));

            const epsInicial = epsOrdenadasCodigo.length > 0 ? epsOrdenadasCodigo[0].etiqueta : "";
            if (epsInicial) selectEps.value = epsInicial;

            dropdownEpsTableroInstance = crearDropdownPowerBI({
                idContenedor: 'contenedor-filtro-eps',
                idTrigger: 'btn-trigger-eps-tablero',
                idLabel: 'lbl-trigger-eps-tablero',
                idArrow: 'arrow-trigger-eps-tablero',
                idMenu: 'menu-dropdown-eps-tablero',
                idInput: 'input-buscar-eps-tablero',
                idBtnLimpiar: 'btn-limpiar-eps-tablero',
                idLista: 'lista-opciones-eps-tablero',
                opciones: opcionesTablero,
                esMultiple: false,
                permitirTodas: false,
                valorInicial: epsInicial,
                onSelect: (val) => {
                    selectEps.value = val;
                    updateSubFilters();
                }
            });

            // 2. DROPDOWN EPS PARA MATRIZ DE INFORMES (Selección múltiple estilo Power BI)
            const opcionesMatrizEps = epsOrdenadasCodigo.map(eps => ({
                value: eps.etiqueta,
                label: eps.etiqueta,
                searchText: `${eps.codPadded} ${eps.nombre}`
            }));

            dropdownEpsMatrizInstance = crearDropdownPowerBI({
                idContenedor: 'contenedor-filtro-eps-matriz',
                idTrigger: 'btn-trigger-eps-matriz',
                idLabel: 'lbl-trigger-eps-matriz',
                idArrow: 'arrow-trigger-eps-matriz',
                idMenu: 'menu-dropdown-eps-matriz',
                idInput: 'input-buscar-eps-matriz',
                idBtnLimpiar: 'btn-limpiar-eps-matriz',
                idLista: 'lista-opciones-eps-matriz',
                opciones: opcionesMatrizEps,
                esMultiple: true,
                permitirTodas: true,
                textoTodas: "Todas",
                valorInicial: [],
                onSelect: () => {
                    actualizarPeriodosMatriz();
                    renderizarMatrizInformes();
                }
            });

            // 3. DROPDOWN PERIODO PARA MATRIZ DE INFORMES (Selección múltiple estilo Power BI)
            dropdownPeriodoMatrizInstance = crearDropdownPowerBI({
                idContenedor: 'contenedor-filtro-periodo-matriz',
                idTrigger: 'btn-trigger-periodo-matriz',
                idLabel: 'lbl-trigger-periodo-matriz',
                idArrow: 'arrow-trigger-periodo-matriz',
                idMenu: 'menu-dropdown-periodo-matriz',
                idInput: 'input-buscar-periodo-matriz',
                idBtnLimpiar: 'btn-limpiar-periodo-matriz',
                idLista: 'lista-opciones-periodo-matriz',
                opciones: [],
                esMultiple: true,
                permitirTodas: true,
                textoTodas: "Todos",
                valorInicial: [],
                onSelect: () => {
                    renderizarMatrizInformes();
                }
            });

            actualizarPeriodosMatriz();

            // 2. DROPDOWN EPS PARA CREADOR DE REPORTES (Selección múltiple en orden creciente de código)
            const opcionesReportesEps = epsOrdenadasCodigo.map(eps => ({
                value: eps.etiqueta,
                label: eps.etiqueta,
                searchText: `${eps.codPadded} ${eps.nombre}`
            }));

            dropdownEpsReportesInstance = crearDropdownPowerBI({
                idContenedor: 'contenedor-filtro-eps-reportes',
                idTrigger: 'btn-trigger-eps-reportes',
                idLabel: 'lbl-trigger-eps-reportes',
                idArrow: 'arrow-trigger-eps-reportes',
                idMenu: 'menu-dropdown-eps-reportes',
                idInput: 'input-buscar-eps-reportes',
                idBtnLimpiar: 'btn-limpiar-eps-reportes',
                idLista: 'lista-opciones-eps-reportes',
                opciones: opcionesReportesEps,
                esMultiple: true,
                permitirTodas: true,
                textoTodas: "Todas",
                valorInicial: [],
                onSelect: () => {
                    generarReporte();
                }
            });

            // 3. DROPDOWN DEPARTAMENTO PARA CREADOR DE REPORTES (Selección múltiple con buscador)
            const setDeptosUnicos = new Set();
            db_global.forEach(item => {
                const dep = String(item.Departamento || '').trim();
                if (dep) setDeptosUnicos.add(dep);
            });
            const deptosOrdenados = Array.from(setDeptosUnicos).sort((a, b) => 
                a.localeCompare(b, 'es', { sensitivity: 'base' })
            );
            const opcionesReportesDepto = deptosOrdenados.map(dep => ({
                value: dep,
                label: dep,
                searchText: dep
            }));

            dropdownDeptoReportesInstance = crearDropdownPowerBI({
                idContenedor: 'contenedor-filtro-depto-reportes',
                idTrigger: 'btn-trigger-depto-reportes',
                idLabel: 'lbl-trigger-depto-reportes',
                idArrow: 'arrow-trigger-depto-reportes',
                idMenu: 'menu-dropdown-depto-reportes',
                idInput: 'input-buscar-depto-reportes',
                idBtnLimpiar: 'btn-limpiar-depto-reportes',
                idLista: 'lista-opciones-depto-reportes',
                opciones: opcionesReportesDepto,
                esMultiple: true,
                permitirTodas: true,
                textoTodas: "Todos",
                valorInicial: [],
                onSelect: () => {
                    generarReporte();
                }
            });

            // 4. Reportes orientado exclusivamente a ICG (no se inicializa filtro de Meta / Indicador)
            dropdownMetaReportesInstance = null;

            const selectServTablero = document.getElementById('filtro-servicio-tablero');
            if (selectServTablero && !selectServTablero.dataset.wired) {
                selectServTablero.dataset.wired = "1";
                selectServTablero.addEventListener('change', () => {
                    updateSubFilters();
                });
            }

            if (epsOrdenadasCodigo.length > 0) updateSubFilters();

            selectEps.addEventListener('change', () => {
                updateSubFilters();
            });

            selectPeriodo.addEventListener('change', () => {
                actualizarBotonesEtapa();
                renderizarTablero();
            });
        }

        function actualizarBotonesEtapa() {
            const epsSelect = document.getElementById('filtro-eps').value;
            const periodoSelect = document.getElementById('filtro-periodo').value;
            if (!epsSelect || !periodoSelect) return;

            const codEps = normalizarCodigoEps(epsSelect);
            const tipoServicio = (codEps === '026' || codEps === '028')
                ? (document.getElementById('filtro-servicio-tablero') ? document.getElementById('filtro-servicio-tablero').value : 'Agua y Saneamiento')
                : 'Agua y Saneamiento';
            const datosEpsPeriodo = db_global.filter(item => 
                normalizarCodigoEps(item.Cod_EP) === codEps && 
                item.Periodo_Regulatorio === periodoSelect &&
                ((codEps === '026' || codEps === '028') ? ((item.Tipo_Servicio || 'Agua y Saneamiento') === tipoServicio) : true)
            );

            const etapasDisponibles = [...new Set(datosEpsPeriodo.map(item => item.Etapa))];
            
            // Orden canónico de etapas
            const ordenEtapas = ['RESULTADO_ACTUAL', 'FISCALIZACIÓN', 'INSTRUCCIÓN', 'DECISIÓN', 'RECONSIDERACIÓN', 'APELACIÓN'];
            etapasDisponibles.sort((a, b) => ordenEtapas.indexOf(a) - ordenEtapas.indexOf(b));

            if (!etapasDisponibles.includes(etapaSeleccionadaGlobal) && etapasDisponibles.length > 0) {
                etapaSeleccionadaGlobal = etapasDisponibles.includes('RESULTADO_ACTUAL') ? 'RESULTADO_ACTUAL' : etapasDisponibles[0];
            }

            const contenedor = document.getElementById('contenedor-botones-etapa');
            contenedor.innerHTML = etapasDisponibles.map(etapa => {
                const esActiva = etapa === etapaSeleccionadaGlobal;
                const nombreMostrar = etapa.replace('_', ' ');
                const claseBtn = esActiva
                    ? 'bg-blue-600 text-white font-bold shadow-md hover:bg-blue-700'
                    : 'bg-slate-100 hover:bg-slate-200 text-slate-700 font-semibold border border-slate-200';
                
                return `
                    <button type="button" onclick="seleccionarEtapa('${etapa}')" 
                            class="px-3.5 py-1.5 rounded-lg text-xs uppercase tracking-wider transition-all duration-150 ${claseBtn}">
                        ${nombreMostrar}
                    </button>
                `;
            }).join('');

            const lblEtapaCabecera = document.getElementById('lbl-etapa');
            if (lblEtapaCabecera) lblEtapaCabecera.innerText = etapaSeleccionadaGlobal.replace('_', ' ');
        }

        function seleccionarEtapa(etapa) {
            etapaSeleccionadaGlobal = etapa;
            actualizarBotonesEtapa();
            // Actualiza únicamente la tabla de metas sin reiniciar todo el tablero
            renderizarSoloTabla();
            if (typeof sincronizarHashUrl === 'function') sincronizarHashUrl();
        }

        function formNum(valor) {
            if (valor === null || valor === undefined || valor === "" || valor === "-") return "-";
            const num = parseFloat(valor);
            if (isNaN(num)) return valor;
            return num % 1 !== 0 ? num.toLocaleString('es-PE', {minimumFractionDigits: 2, maximumFractionDigits: 2}) : num.toLocaleString('es-PE');
        }

        function obtenerColorIci(valor) {
            if (valor === null || valor === undefined || valor === "" || valor === "-") return "";
            const v = parseFloat(valor);
            if (isNaN(v)) return "";
            if (v >= 100) return "ici-green";
            if (v >= 80) return "ici-yellow";
            return "ici-red";
        }

        function obtenerColorIcg(valor) {
            if (valor === null || valor === undefined || valor === "" || valor === "-") return "";
            const v = parseFloat(valor);
            if (isNaN(v)) return "";
            if (v >= 100) return "ici-green";
            if (v >= 85) return "ici-yellow";
            return "ici-red";
        }

        function obtenerTextoTamano(tam) {
            if (!tam) return '-';
            const t = String(tam).trim().toUpperCase();
            if (t === 'P') return 'Pequeña';
            if (t === 'M') return 'Mediana';
            if (t === 'G') return 'Grande';
            if (t === 'SG') return 'Super grande';
            return tam;
        }

        function renderizarTablero() {
            const epsSelect = document.getElementById('filtro-eps').value;
            if (!epsSelect) return;
            const codEps = normalizarCodigoEps(epsSelect);
            const periodoSelect = document.getElementById('filtro-periodo').value;

            // Actualizar etiquetas en Módulo 1 (Evaluación) si existen
            const lblEps = document.getElementById('lbl-eps');
            const lblPeriodo = document.getElementById('lbl-periodo');
            if (lblEps) lblEps.innerText = epsSelect;
            if (lblPeriodo) lblPeriodo.innerText = periodoSelect;

            // Actualizar etiquetas en Módulo 2 (Matriz de Informes)
            const lblMatrizEps = document.getElementById('lbl-matriz-eps');
            const lblMatrizPeriodo = document.getElementById('lbl-matriz-periodo');
            if (lblMatrizEps) lblMatrizEps.innerText = epsSelect;
            if (lblMatrizPeriodo) lblMatrizPeriodo.innerText = periodoSelect;

            // Datos generales de la EPS para Badges y Tarjeta Resumen (vía índice O(1))
            const datosEps = indiceGlobalPorEpsPeriodo.get(`${codEps}|${periodoSelect}`) || [];

            const badgeDepto = document.getElementById('badge-depto');
            const badgeTamano = document.getElementById('badge-tamano');
            const badgeMatrizDepto = document.getElementById('badge-matriz-depto');
            const badgeMatrizTamano = document.getElementById('badge-matriz-tamano');

            // Actualizar datos de la EPS en la tarjeta / recuadro de Evaluación
            const cardEpsNombre = document.getElementById('card-eps-nombre');
            const cardEpsCodigo = document.getElementById('card-eps-codigo');
            const cardEpsPeriodo = document.getElementById('card-eps-periodo');
            const cardEpsTamano = document.getElementById('card-eps-tamano');
            const cardEpsRegion = document.getElementById('card-eps-region');

            const partesEps = epsSelect.split(/[.|]/);
            const codEpsFallback = normalizarCodigoEps(partesEps[0]);
            const nombreEpsFallback = epsSelect.replace(/^\d+[\.\s\|]+/, '').trim();

            const datoReferencia = datosEps.length > 0 ? datosEps[0] : (indiceGlobalPorEps.get(codEps) || null);

            if (cardEpsNombre) {
                const nombreMostrar = (datoReferencia && datoReferencia.Nombre_EPS) ? datoReferencia.Nombre_EPS : nombreEpsFallback;
                cardEpsNombre.innerText = nombreMostrar;
                cardEpsNombre.title = nombreMostrar;
            }
            if (cardEpsCodigo) {
                const codMostrar = (datoReferencia && datoReferencia.Cod_EP) ? datoReferencia.Cod_EP : codEpsFallback;
                cardEpsCodigo.innerText = codMostrar;
            }
            if (cardEpsPeriodo) {
                cardEpsPeriodo.innerText = periodoSelect || '-';
                cardEpsPeriodo.title = periodoSelect || '-';
            }
            if (cardEpsTamano) {
                const tamanoTexto = (datoReferencia && datoReferencia.Tamano_EPS) ? obtenerTextoTamano(datoReferencia.Tamano_EPS) : '-';
                cardEpsTamano.innerText = tamanoTexto;
                cardEpsTamano.title = tamanoTexto;
            }
            if (cardEpsRegion) {
                const regionMostrar = (datoReferencia && datoReferencia.Departamento) ? datoReferencia.Departamento : '-';
                cardEpsRegion.innerText = regionMostrar;
                cardEpsRegion.title = regionMostrar;
            }

            if (datosEps.length > 0) {
                const primerDato = datosEps[0];
                if (primerDato.Departamento) {
                    if (badgeDepto) {
                        badgeDepto.innerText = '📍 ' + primerDato.Departamento;
                        badgeDepto.classList.remove('hidden');
                    }
                    if (badgeMatrizDepto) {
                        badgeMatrizDepto.innerText = '📍 ' + primerDato.Departamento;
                        badgeMatrizDepto.classList.remove('hidden');
                    }
                } else {
                    if (badgeDepto) badgeDepto.classList.add('hidden');
                    if (badgeMatrizDepto) badgeMatrizDepto.classList.add('hidden');
                }

                if (primerDato.Tamano_EPS) {
                    const tamTexto = obtenerTextoTamano(primerDato.Tamano_EPS);
                    if (badgeTamano) {
                        badgeTamano.innerText = '🏢 EPS ' + tamTexto;
                        badgeTamano.classList.remove('hidden');
                    }
                    if (badgeMatrizTamano) {
                        badgeMatrizTamano.innerText = '🏢 EPS ' + tamTexto;
                        badgeMatrizTamano.classList.remove('hidden');
                    }
                } else {
                    if (badgeTamano) badgeTamano.classList.add('hidden');
                    if (badgeMatrizTamano) badgeMatrizTamano.classList.add('hidden');
                }
            }

            // Determinar Tipo de Servicio para el filtro activo (en SEDAPAL 026 y SEDALIB 028)
            const tipoServicioSelect = (codEps === '026' || codEps === '028')
                ? (document.getElementById('filtro-servicio-tablero') ? document.getElementById('filtro-servicio-tablero').value : 'Agua y Saneamiento')
                : 'Agua y Saneamiento';

            // Actualizar Acceso oficial al Estudio Tarifario según la EPS y Periodo visualizados
            actualizarAccesoEstudioTarifario(codEps, periodoSelect, tipoServicioSelect);

            // Renderizar la tabla de metas para la etapa activa (Matriz de Informes se renderiza al abrir su módulo)
            renderizarSoloTabla();
            if (typeof sincronizarHashUrl === 'function') sincronizarHashUrl();
        }

        // =========================================================================
        // ACCESO OFICIAL AL ESTUDIO TARIFARIO POR EPS Y PERIODO REGULATORIO
        // =========================================================================
        function toggleDropdownEstudios(e, menuId) {
            if (e) {
                e.stopPropagation();
                e.preventDefault();
            }
            const menu = document.getElementById(menuId);
            if (!menu) return;
            const estaOculto = menu.classList.contains('hidden');
            const todosLosMenus = document.querySelectorAll('.menu-dropdown-estudios');
            todosLosMenus.forEach(m => m.classList.add('hidden'));
            if (estaOculto) {
                menu.classList.remove('hidden');
            }
        }

        window.addEventListener('click', function(e) {
            if (!e.target.closest('#wrapper-dropdown-card-et') && !e.target.closest('#wrapper-dropdown-header-et')) {
                const menus = document.querySelectorAll('.menu-dropdown-estudios');
                menus.forEach(m => m.classList.add('hidden'));
            }
        });

        function obtenerEstudiosTarifarios(codEpsParam, periodoParam, tipoServicioParam) {
            if (typeof db_estudios_tarifarios === 'undefined' || !Array.isArray(db_estudios_tarifarios)) {
                return [];
            }
            const codNorm = normalizarCodigoEps(codEpsParam);
            const esEspecial = (codNorm === '026' || codNorm === '028');
            const srvNorm = (tipoServicioParam && tipoServicioParam.toLowerCase().includes('subterr')) ? 'subterr' : 'agua';

            let perBase = String(periodoParam || '').trim().toUpperCase();
            const m = perBase.match(/\b(I{1,3}|IV|V)\s*PR\b/);
            if (m) perBase = m[0];
            else {
                const m2 = perBase.match(/\b(I{1,3}|IV|V)\b/);
                if (m2) perBase = m2[1] + ' PR';
            }

            return db_estudios_tarifarios.filter(item => {
                if (normalizarCodigoEps(item.cod_ep) !== codNorm) return false;
                if (esEspecial) {
                    const itemSrv = (item.tipo_servicio && item.tipo_servicio.toLowerCase().includes('subterr')) ? 'subterr' : 'agua';
                    if (itemSrv !== srvNorm) return false;
                }
                const itemPerBase = (item.periodo_base || '').trim().toUpperCase();
                const itemPer = (item.periodo || '').trim().toUpperCase();
                return (itemPerBase === perBase || itemPer === perBase || itemPer.startsWith(perBase));
            });
        }

        function actualizarAccesoEstudioTarifario(codEps, periodo, tipoServicio) {
            const contCard = document.getElementById('contenedor-card-estudio-tarifario');
            const contHeader = document.getElementById('contenedor-header-estudio-tarifario');
            if (!contCard && !contHeader) return;

            const estudios = obtenerEstudiosTarifarios(codEps, periodo, tipoServicio);
            const estudiosConLink = estudios.filter(e => e.link && e.link.trim() !== '');

            // 1. RENDER EN FICHA CONSOLIDADA EPS (Badge / Botón en cabecera de la tarjeta)
            if (contCard) {
                if (estudiosConLink.length === 0) {
                    const mensajeTooltip = estudios.length > 0 
                        ? 'Estudio Tarifario registrado pero sin enlace digital disponible' 
                        : 'No se encontró Estudio Tarifario para este periodo';
                    contCard.innerHTML = `
                        <button type="button" disabled
                                class="inline-flex items-center gap-1.5 px-2.5 py-0.5 rounded-full text-[10.5px] font-semibold text-slate-400 bg-slate-100 border border-slate-200 cursor-not-allowed opacity-75 shadow-sm select-none"
                                title="${escaparHtml(mensajeTooltip)}">
                            <svg class="w-3 h-3 text-slate-400" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M9 12h6m-6 4h6m2 5H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z"/></svg>
                            <span>Estudio Tarifario</span>
                        </button>
                    `;
                } else if (estudiosConLink.length === 1) {
                    const est = estudiosConLink[0];
                    const tooltipTexto = `Ver Estudio Tarifario Oficial (${est.tipo || 'Definitivo'}) • Quinquenio: ${est.quinquenio || ''} ${est.fecha_aprobacion ? '• Aprobación: ' + est.fecha_aprobacion : ''}`;
                    contCard.innerHTML = `
                        <a href="${escaparHtml(est.link)}" target="_blank" rel="noopener noreferrer"
                           class="inline-flex items-center gap-1.5 px-2.5 py-0.5 rounded-full text-[10.5px] font-bold text-blue-900 bg-blue-100/90 hover:bg-blue-200/90 border border-blue-300/80 shadow-sm hover:shadow-sm transition transform hover:-translate-y-0.5 select-none"
                           title="${escaparHtml(tooltipTexto)}">
                            <svg class="w-3 h-3 text-blue-700" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M9 12h6m-6 4h6m2 5H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z"/></svg>
                            <span>Estudio Tarifario</span>
                            <svg class="w-2.5 h-2.5 text-blue-600 opacity-80" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M10 6H6a2 2 0 00-2 2v10a2 2 0 002 2h10a2 2 0 002-2v-4M14 4h6m0 0v6m0-6L10 14"/></svg>
                        </a>
                    `;
                } else {
                    let itemsHtml = '';
                    estudiosConLink.forEach(e => {
                        itemsHtml += `
                            <a href="${escaparHtml(e.link)}" target="_blank" rel="noopener noreferrer"
                               class="flex items-start gap-2 px-3 py-2 hover:bg-blue-50/80 transition text-slate-700 hover:text-blue-900 group">
                                <svg class="w-4 h-4 text-blue-600 shrink-0 mt-0.5" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M9 12h6m-6 4h6m2 5H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z"/></svg>
                                <div class="flex-1 text-left min-w-0">
                                    <div class="text-[11px] font-bold text-slate-800 group-hover:text-blue-900 flex items-center justify-between">
                                        <span class="truncate pr-1">${escaparHtml(e.tipo || 'Estudio Tarifario')}</span>
                                        <span class="text-[9.5px] font-extrabold text-blue-700 bg-blue-100 px-1.5 py-0.2 rounded shrink-0">${escaparHtml(e.periodo)}</span>
                                    </div>
                                    <p class="text-[9.5px] text-slate-500 mt-0.5 truncate">${e.quinquenio ? 'Quinquenio: ' + escaparHtml(e.quinquenio) : ''} ${e.fecha_aprobacion ? '• Aprob: ' + escaparHtml(e.fecha_aprobacion) : ''}</p>
                                </div>
                                <svg class="w-3.5 h-3.5 text-slate-400 group-hover:text-blue-600 shrink-0 mt-0.5" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M10 6H6a2 2 0 00-2 2v10a2 2 0 002 2h10a2 2 0 002-2v-4M14 4h6m0 0v6m0-6L10 14"/></svg>
                            </a>
                        `;
                    });

                    contCard.innerHTML = `
                        <div class="relative inline-block text-left" id="wrapper-dropdown-card-et">
                            <button type="button" onclick="toggleDropdownEstudios(event, 'menu-card-et')"
                                    class="inline-flex items-center gap-1.5 px-2.5 py-0.5 rounded-full text-[10.5px] font-bold text-blue-900 bg-blue-100/90 hover:bg-blue-200/90 border border-blue-300/80 shadow-sm hover:shadow-sm transition cursor-pointer select-none"
                                    title="Existen ${estudiosConLink.length} versiones del Estudio Tarifario (Definitivo y Modificado)">
                                <svg class="w-3 h-3 text-blue-700" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M9 12h6m-6 4h6m2 5H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z"/></svg>
                                <span>Estudios Tarifarios (${estudiosConLink.length})</span>
                                <svg class="w-2.5 h-2.5 text-blue-700 opacity-90 ml-0.5" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M19 9l-7 7-7-7"/></svg>
                            </button>
                            <div id="menu-card-et" class="menu-dropdown-estudios hidden absolute right-0 top-full mt-1.5 w-72 bg-white rounded-xl shadow-2xl border border-slate-200 z-50 py-1 divide-y divide-slate-100 overflow-hidden text-xs">
                                <div class="px-3 py-1.5 bg-slate-50 border-b border-slate-100 text-[10px] font-bold text-slate-500 uppercase tracking-wider">
                                    Versiones del Estudio Tarifario
                                </div>
                                ${itemsHtml}
                            </div>
                        </div>
                    `;
                }
            }

            // 2. RENDER EN HEADER SUPERIOR (Botón de acción en la barra de Resultados de Evaluación)
            if (contHeader) {
                if (estudiosConLink.length === 0) {
                    const mensajeTooltip = estudios.length > 0 
                        ? 'Estudio Tarifario registrado pero sin enlace digital disponible' 
                        : 'No se encontró Estudio Tarifario para este periodo';
                    contHeader.innerHTML = `
                        <button type="button" disabled
                                class="px-3.5 py-2 border border-slate-200 rounded text-slate-400 bg-slate-50 text-xs font-semibold flex items-center gap-1.5 cursor-not-allowed opacity-75 shadow-sm"
                                title="${escaparHtml(mensajeTooltip)}">
                            <svg class="w-3.5 h-3.5 text-slate-400" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M9 12h6m-6 4h6m2 5H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z"/></svg>
                            <span>Estudio Tarifario</span>
                        </button>
                    `;
                } else if (estudiosConLink.length === 1) {
                    const est = estudiosConLink[0];
                    const tooltipTexto = `Abrir Estudio Tarifario Oficial (${est.tipo || 'Definitivo'}) • Quinquenio: ${est.quinquenio || ''}`;
                    contHeader.innerHTML = `
                        <a href="${escaparHtml(est.link)}" target="_blank" rel="noopener noreferrer"
                           class="px-3.5 py-2 border border-blue-200 rounded text-[#003366] bg-blue-50/90 hover:bg-blue-100 text-xs font-bold flex items-center gap-1.5 shadow-sm hover:shadow transition transform hover:-translate-y-0.5 select-none"
                           title="${escaparHtml(tooltipTexto)}">
                            <svg class="w-4 h-4 text-blue-700" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M9 12h6m-6 4h6m2 5H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z"/></svg>
                            <span>Estudio Tarifario</span>
                            <svg class="w-3 h-3 text-blue-600 opacity-80" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M10 6H6a2 2 0 00-2 2v10a2 2 0 002 2h10a2 2 0 002-2v-4M14 4h6m0 0v6m0-6L10 14"/></svg>
                        </a>
                    `;
                } else {
                    let itemsHeaderHtml = '';
                    estudiosConLink.forEach(e => {
                        itemsHeaderHtml += `
                            <a href="${escaparHtml(e.link)}" target="_blank" rel="noopener noreferrer"
                               class="flex items-start gap-2.5 px-3.5 py-2 hover:bg-blue-50/80 transition text-slate-700 hover:text-blue-900 group">
                                <svg class="w-4 h-4 text-blue-600 shrink-0 mt-0.5" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M9 12h6m-6 4h6m2 5H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z"/></svg>
                                <div class="flex-1 text-left min-w-0">
                                    <div class="text-[11.5px] font-bold text-slate-800 group-hover:text-blue-900 flex items-center justify-between">
                                        <span class="truncate pr-1">${escaparHtml(e.tipo || 'Estudio Tarifario')}</span>
                                        <span class="text-[10px] font-extrabold text-blue-700 bg-blue-100 px-1.5 py-0.2 rounded shrink-0">${escaparHtml(e.periodo)}</span>
                                    </div>
                                    <p class="text-[10px] text-slate-500 mt-0.5 truncate">${e.quinquenio ? 'Quinquenio: ' + escaparHtml(e.quinquenio) : ''} ${e.fecha_aprobacion ? '• Aprob: ' + escaparHtml(e.fecha_aprobacion) : ''}</p>
                                </div>
                                <svg class="w-3.5 h-3.5 text-slate-400 group-hover:text-blue-600 shrink-0 mt-0.5" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M10 6H6a2 2 0 00-2 2v10a2 2 0 002 2h10a2 2 0 002-2v-4M14 4h6m0 0v6m0-6L10 14"/></svg>
                            </a>
                        `;
                    });

                    contHeader.innerHTML = `
                        <div class="relative inline-block text-left" id="wrapper-dropdown-header-et">
                            <button type="button" onclick="toggleDropdownEstudios(event, 'menu-header-et')"
                                    class="px-3.5 py-2 border border-blue-200 rounded text-[#003366] bg-blue-50/90 hover:bg-blue-100 text-xs font-bold flex items-center gap-1.5 shadow-sm hover:shadow transition transform hover:-translate-y-0.5 cursor-pointer select-none"
                                    title="Ver ${estudiosConLink.length} versiones del Estudio Tarifario (Definitivo y Modificado)">
                                <svg class="w-4 h-4 text-blue-700" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M9 12h6m-6 4h6m2 5H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z"/></svg>
                                <span>Estudio Tarifario (${estudiosConLink.length})</span>
                                <svg class="w-3 h-3 text-blue-700 ml-0.5" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M19 9l-7 7-7-7"/></svg>
                            </button>
                            <div id="menu-header-et" class="menu-dropdown-estudios hidden absolute right-0 top-full mt-1.5 w-80 bg-white rounded-xl shadow-2xl border border-slate-200 z-50 py-1.5 divide-y divide-slate-100 overflow-hidden text-xs">
                                <div class="px-3.5 py-2 bg-slate-50 border-b border-slate-100 text-[10px] font-bold text-slate-500 uppercase tracking-wider">
                                    Versiones del Estudio Tarifario
                                </div>
                                ${itemsHeaderHtml}
                            </div>
                        </div>
                    `;
                }
            }
        }

        function obtenerAniosBaseNums(codEpsParam, periodo, tipoServicio = 'Agua y Saneamiento') {
            const codEps = normalizarCodigoEps(codEpsParam);
            const srv = tipoServicio || 'Agua y Saneamiento';
            if (typeof MAPA_ANIOS_PERIODO !== 'undefined') {
                const claveSrv = `${codEps}_${periodo}_${srv}`;
                const claveGen = `${codEps}_${periodo}`;
                const listaMapa = MAPA_ANIOS_PERIODO[claveSrv] || MAPA_ANIOS_PERIODO[claveGen];
                if (Array.isArray(listaMapa) && listaMapa.length > 0) {
                    return [...listaMapa];
                }
            }
            if (db_informes && Array.isArray(db_informes)) {
                const nums = new Set();
                db_informes.forEach(item => {
                    if (normalizarCodigoEps(item.Cod_EP) !== codEps) return;
                    if (item.Periodo_Regulatorio !== periodo) return;
                    if ((codEps === '026' || codEps === '028') && srv) {
                        if ((item.Tipo_Servicio || 'Agua y Saneamiento') !== srv) return;
                    }
                    const m = String(item.Año_Regulatorio || '').trim().match(/^Año\s*(\d+)$/i);
                    if (m) {
                        const n = parseInt(m[1], 10);
                        if (n >= 1 && n <= 5) nums.add(n);
                    }
                });
                if (nums.size > 0) {
                    return Array.from(nums).sort((a, b) => a - b);
                }
            }
            return [1, 2, 3, 4, 5];
        }

        function actualizarTarjetaTemporalidad(codEpsParam, periodo, ptColumns = [], aniosBaseNums = null) {
            const cardEpsQuinquenioBadge = document.getElementById('card-eps-quinquenio-badge');
            const cardAniosGrid = document.getElementById('card-anios-grid');
            const cardAniosConteo = document.getElementById('card-anios-conteo');

            const codEps = normalizarCodigoEps(codEpsParam);
            const clavePR = `${codEps}_${periodo}`;
            const quinquenioActual = (typeof MAPA_QUINQUENIOS !== 'undefined' ? MAPA_QUINQUENIOS[clavePR] : '')
                || ((db_informes ? (db_informes.find(i => normalizarCodigoEps(i.Cod_EP) === codEps && i.Periodo_Regulatorio === periodo && i.Quinquenio) || {}).Quinquenio : '') || '');

            if (cardEpsQuinquenioBadge) {
                if (quinquenioActual) {
                    cardEpsQuinquenioBadge.innerText = quinquenioActual;
                    cardEpsQuinquenioBadge.classList.remove('hidden');
                } else {
                    cardEpsQuinquenioBadge.innerText = '-';
                }
            }

            if (cardAniosGrid) {
                const nums = (Array.isArray(aniosBaseNums) && aniosBaseNums.length > 0)
                    ? aniosBaseNums
                    : obtenerAniosBaseNums(codEps, periodo);
                const aniosBase = nums.map(n => 'Año ' + n);
                const aniosTotales = [...aniosBase, ...(Array.isArray(ptColumns) ? ptColumns : [])];
                
                let htmlAnios = '';
                aniosTotales.forEach(an => {
                    const claveAn = `${codEps}_${periodo}_${an}`;
                    const rangoAn = (typeof MAPA_RANGOS_ANIOS !== 'undefined' ? MAPA_RANGOS_ANIOS[claveAn] : '')
                        || ((db_informes ? (db_informes.find(i => normalizarCodigoEps(i.Cod_EP) === codEps && i.Periodo_Regulatorio === periodo && i.Año_Regulatorio === an && i.Rango_Anio) || {}).Rango_Anio : '') || '-');
                    
                    htmlAnios += `
                        <div class="flex items-center justify-between gap-1 px-2 py-1 bg-slate-50 hover:bg-slate-100 rounded-md border border-slate-200/70 text-xs transition">
                            <span class="font-black text-[#003366] text-[10.5px] shrink-0">${an}</span>
                            <span class="font-semibold text-slate-600 text-[9px] bg-white px-1.5 py-0.5 rounded border border-slate-200/60 shadow-sm whitespace-nowrap">${rangoAn}</span>
                        </div>
                    `;
                });
                cardAniosGrid.innerHTML = htmlAnios;
                if (cardAniosConteo) cardAniosConteo.innerText = `${aniosTotales.length} años`;
            }
        }

        function renderizarSoloTabla() {
            const epsSelect = document.getElementById('filtro-eps').value;
            if (!epsSelect) return;
            const codEps = normalizarCodigoEps(epsSelect);
            const periodoSelect = document.getElementById('filtro-periodo').value;
            const etapaActual = etapaSeleccionadaGlobal;

            const lblEtapa = document.getElementById('lbl-etapa');
            if (lblEtapa) lblEtapa.innerText = etapaActual ? etapaActual.replace('_', ' ') : '-';

            // Detectar todos los años transitorios (PT) asociados a esta EPS y Periodo
            const tipoServicioSelect = (codEps === '026' || codEps === '028')
                ? (document.getElementById('filtro-servicio-tablero') ? document.getElementById('filtro-servicio-tablero').value : 'Agua y Saneamiento')
                : 'Agua y Saneamiento';

            const datosBasePeriodo = indiceGlobalPorEpsPeriodo.get(`${codEps}|${periodoSelect}`) || [];
            const datosPeriodo = (codEps === '026' || codEps === '028')
                ? datosBasePeriodo.filter(item => (item.Tipo_Servicio || 'Agua y Saneamiento') === tipoServicioSelect)
                : datosBasePeriodo;
            const ptSet = new Set();
            datosPeriodo.forEach(item => {
                const a = String(item.Año_Regulatorio || '').trim();
                const m = a.match(/^PT\s*(\d+)/i);
                if (m) ptSet.add('PT ' + m[1]);
            });
            const ptColumns = Array.from(ptSet).sort((a, b) => {
                const na = parseInt(a.replace(/\D/g, ''), 10) || 0;
                const nb = parseInt(b.replace(/\D/g, ''), 10) || 0;
                return na - nb;
            });

            const aniosBaseNums = obtenerAniosBaseNums(codEps, periodoSelect, tipoServicioSelect);

            // Actualizar tarjeta de Periodo Regulatorio y sus Años (Vigencia y Temporalidad)
            actualizarTarjetaTemporalidad(codEps, periodoSelect, ptColumns, aniosBaseNums);

            // Actualizar dinámicamente la cabecera de la tabla
            const thead = document.getElementById('tabla-cabecera') || document.querySelector('.tabla-sunass thead');
            if (thead) {
                const thAniosBase = aniosBaseNums.map(n => `<th class="w-12">Año ${n}</th>`).join('');
                let thPtObtenido = '';
                let thPtIci = '';
                ptColumns.forEach(pt => {
                    thPtObtenido += `<th class="w-12 bg-[#001833] text-amber-200" title="Año Transitorio ${pt}">${pt}</th>`;
                    thPtIci += `<th class="w-12 bg-[#001833] text-amber-200" title="Año Transitorio ${pt}">${pt}</th>`;
                });

                thead.innerHTML = `
                    <tr>
                        <th rowspan="2" class="w-10">N°</th>
                        <th rowspan="2" class="w-1/4 min-w-[280px]">Metas de gestión / Localidad</th>
                        <th rowspan="2" class="w-20">Unidad<br>medida</th>
                        <th colspan="${2 + aniosBaseNums.length}">Valor meta</th>
                        <th colspan="${1 + aniosBaseNums.length + ptColumns.length}">Valor obtenido</th>
                        <th colspan="${aniosBaseNums.length + ptColumns.length}">Índice de Cumplimiento (ICI)</th>
                    </tr>
                    <tr class="text-[11px] uppercase tracking-wider bg-[#002244]">
                        <th class="w-14 bg-[#001833]">Año Base</th>
                        ${thAniosBase}
                        <th class="w-14 bg-[#001833]">Acum.</th>
                        ${thAniosBase}
                        ${thPtObtenido}
                        <th class="w-14 bg-[#001833]">Acum.</th>
                        ${thAniosBase}
                        ${thPtIci}
                    </tr>
                `;
            }

            const datosFiltrados = datosPeriodo.filter(item => item.Etapa === etapaActual);

            const tbody = document.getElementById('tabla-cuerpo');
            tbody.innerHTML = '';

            const totalCols = 6 + (aniosBaseNums.length * 3) + (ptColumns.length * 2);
            if (datosFiltrados.length === 0) {
                tbody.innerHTML = `<tr><td colspan="${totalCols}" class="text-center py-10 text-amber-600 font-bold">No hay metas registradas en la etapa '${etapaActual.replace('_', ' ')}' para este periodo.</td></tr>`;
                document.getElementById('kpi-total-metas').innerText = "0";
                if (miGraficoICG) miGraficoICG.destroy();
                dibujarGraficosIci([], [], aniosBaseNums);
                return;
            }

            // Construir Pivot con Año Base, Años Base del periodo, PT y Acumulado
            const metasPivot = new Map();
            datosFiltrados.forEach(fila => {
                const clave = fila.ID_Meta_General + "|" + (fila.Meta_Principal || "") + "|" + fila.Descripcion_Especifica;
                if (!metasPivot.has(clave)) {
                    metasPivot.set(clave, {
                        id: fila.ID_Meta_General,
                        meta_principal: fila.Meta_Principal || "",
                        descripcion: fila.Descripcion_Especifica,
                        unidad: fila.Unidad_Medida || "",
                        nivel: fila.Nivel_Evaluacion,
                        base: null,
                        meta: {1:null, 2:null, 3:null, 4:null, 5:null},
                        meta_acum: null,
                        ejec: {1:null, 2:null, 3:null, 4:null, 5:null},
                        ejec_acum: null,
                        ici:  {1:null, 2:null, 3:null, 4:null, 5:null},
                        ejec_pt: {},
                        ici_pt: {}
                    });
                }

                const strAnio = String(fila.Año_Regulatorio || '').trim().toUpperCase();
                const obj = metasPivot.get(clave);

                if (strAnio.includes('BASE')) {
                    obj.base = fila.Valor_Exigido;
                } else if (strAnio.includes('ACUM')) {
                    obj.meta_acum = fila.Valor_Exigido;
                    obj.ejec_acum = fila.Valor_Ejecutado;
                } else if (/^PT\s*(\d+)/i.test(strAnio)) {
                    const match = strAnio.match(/^PT\s*(\d+)/i);
                    const ptKey = 'PT ' + match[1];
                    obj.ejec_pt[ptKey] = fila.Valor_Ejecutado;
                    obj.ici_pt[ptKey] = fila.ICI;
                } else {
                    const match = strAnio.match(/(?:AÑO|A\u00d1O)?\s*(\d+)/i);
                    if (match) {
                        const numAnio = parseInt(match[1], 10);
                        if (numAnio >= 1 && numAnio <= 5) {
                            obj.meta[numAnio] = fila.Valor_Exigido;
                            obj.ejec[numAnio] = fila.Valor_Ejecutado;
                            obj.ici[numAnio] = fila.ICI;
                        }
                    }
                }
            });

            const metasArray = Array.from(metasPivot.values());
            const metasNormales = metasArray.filter(m => String(m.id).toUpperCase() !== 'ICG');
            const filaIcg = metasArray.find(m => String(m.id).toUpperCase() === 'ICG');

            let conteoMetasAprobadas = 0;

            metasNormales.forEach(fila => {
                const esLocalidad = fila.nivel === 'Localidad';
                if (!esLocalidad && fila.id && !isNaN(parseInt(fila.id))) {
                    conteoMetasAprobadas++;
                }

                const idMostrar = esLocalidad ? '' : fila.id;
                const claseFondo = esLocalidad ? 'bg-slate-50' : 'bg-white';
                const claseTextoDesc = esLocalidad ? 'pl-8 italic text-slate-500 font-medium' : 'font-bold text-gray-900';

                let tr = document.createElement('tr');
                tr.className = claseFondo;
                
                let html = `
                    <td class="text-center font-bold text-slate-500">${idMostrar}</td>
                    <td class="${claseTextoDesc}">${fila.descripcion}</td>
                    <td class="text-center text-gray-500">${fila.unidad === '-' || !fila.unidad ? '' : fila.unidad}</td>
                `;

                // 1. Valor Meta: Año Base + Años Base del Periodo + Acumulado
                html += `<td class="text-center bg-slate-50 font-medium text-slate-700">${formNum(fila.base)}</td>`;
                aniosBaseNums.forEach(i => {
                    html += `<td class="text-center">${formNum(fila.meta[i])}</td>`;
                });
                html += `<td class="text-center bg-blue-50/60 font-bold text-blue-900">${formNum(fila.meta_acum)}</td>`;

                // 2. Valor Obtenido: Años Base del Periodo + PTs + Acumulado
                aniosBaseNums.forEach(i => {
                    html += `<td class="text-center">${formNum(fila.ejec[i])}</td>`;
                });
                ptColumns.forEach(pt => {
                    const valPt = fila.ejec_pt[pt];
                    html += `<td class="text-center bg-slate-50/50">${formNum(valPt)}</td>`;
                });
                html += `<td class="text-center bg-blue-50/60 font-bold text-blue-900">${formNum(fila.ejec_acum)}</td>`;

                // 3. ICI: Años Base del Periodo + PTs
                aniosBaseNums.forEach(i => {
                    let iciVal = fila.ici[i];
                    if (iciVal !== null && iciVal !== undefined && iciVal !== "" && iciVal !== "-") {
                        const claseColor = obtenerColorIci(iciVal);
                        html += `<td class="text-center ${claseColor}">${formNum(iciVal)}</td>`;
                    } else {
                        html += `<td class="text-center text-gray-300">-</td>`;
                    }
                });
                ptColumns.forEach(pt => {
                    let iciVal = fila.ici_pt[pt];
                    if (iciVal !== null && iciVal !== undefined && iciVal !== "" && iciVal !== "-") {
                        const claseColor = obtenerColorIci(iciVal);
                        html += `<td class="text-center ${claseColor}">${formNum(iciVal)}</td>`;
                    } else {
                        html += `<td class="text-center text-gray-300">-</td>`;
                    }
                });

                tr.innerHTML = html;
                tbody.appendChild(tr);
            });

            document.getElementById('kpi-total-metas').innerText = conteoMetasAprobadas;

            if (filaIcg) {
                let trIcg = document.createElement('tr');
                trIcg.className = 'icg-row shadow-md'; 
                let htmlIcg = `<td class="text-center">-</td><td class="tracking-wide">${filaIcg.descripcion}</td><td class="text-center text-blue-200">%</td>`;
                
                // Meta: 2 (Año Base + Acum) + Años Base del Periodo
                const celdasMeta = 2 + aniosBaseNums.length;
                for (let i = 1; i <= celdasMeta; i++) htmlIcg += `<td class="text-center border-[#003366] text-[#003366]">-</td>`;
                
                // Obtenido: Años Base del Periodo + PTs + 1 (Acum)
                const celdasObt = 1 + aniosBaseNums.length + ptColumns.length;
                for (let i = 1; i <= celdasObt; i++) htmlIcg += `<td class="text-center border-[#003366] text-[#003366]">-</td>`;
                
                // ICI: Años Base del Periodo
                aniosBaseNums.forEach(i => {
                    let val = filaIcg.ici[i];
                    if (val !== null && val !== undefined && val !== "" && val !== "-") {
                        let claseColor = obtenerColorIcg(val);
                        htmlIcg += `<td class="text-center ${claseColor}" style="color: ${claseColor.includes('yellow') ? 'black' : 'white'}; border: 1px solid white; font-size: 0.95rem;">${formNum(val)}</td>`;
                    } else {
                        htmlIcg += `<td class="text-center text-blue-800 border-[#003366]">-</td>`;
                    }
                });

                // ICI: PTs
                ptColumns.forEach(pt => {
                    let val = filaIcg.ici_pt[pt];
                    if (val !== null && val !== undefined && val !== "" && val !== "-") {
                        let claseColor = obtenerColorIcg(val);
                        htmlIcg += `<td class="text-center ${claseColor}" style="color: ${claseColor.includes('yellow') ? 'black' : 'white'}; border: 1px solid white; font-size: 0.95rem;">${formNum(val)}</td>`;
                    } else {
                        htmlIcg += `<td class="text-center text-blue-800 border-[#003366]">-</td>`;
                    }
                });

                trIcg.innerHTML = htmlIcg;
                tbody.appendChild(trIcg);
            }

            dibujarGrafico(filaIcg, ptColumns, aniosBaseNums);
            dibujarGraficosIci(metasNormales, ptColumns, aniosBaseNums);
        }

        // ========================================================
        // UTILIDADES Y CONTEO DE DOCUMENTOS DE LA MATRIZ (4 TARJETAS)

        function dibujarGrafico(datosIcg, ptColumns = [], aniosBaseNums = [1, 2, 3, 4, 5]) {
            const canvasEl = document.getElementById('graficoICG');
            if (!canvasEl) return;
            const ctx = canvasEl.getContext('2d');
            if (miGraficoICG) miGraficoICG.destroy();

            const nums = (Array.isArray(aniosBaseNums) && aniosBaseNums.length > 0) ? aniosBaseNums : [1, 2, 3, 4, 5];
            const etiquetas = nums.map(n => 'Año ' + n);
            let valores = new Array(nums.length).fill(null);
            let coloresPuntos = [];

            if (datosIcg) {
                nums.forEach((i, idx) => {
                    let val = datosIcg.ici[i];
                    if (val !== null && val !== undefined && val !== "" && val !== "-") {
                        let num = parseFloat(val);
                        valores[idx] = num;
                        if (num >= 100) coloresPuntos.push('#059669'); 
                        else if (num >= 85) coloresPuntos.push('#d97706'); 
                        else coloresPuntos.push('#dc2626'); 
                    } else {
                        coloresPuntos.push('#cbd5e1'); 
                    }
                });

                if (ptColumns && ptColumns.length > 0) {
                    ptColumns.forEach(pt => {
                        etiquetas.push(pt);
                        let val = datosIcg.ici_pt ? datosIcg.ici_pt[pt] : null;
                        if (val !== null && val !== undefined && val !== "" && val !== "-") {
                            let num = parseFloat(val);
                            valores.push(num);
                            if (num >= 100) coloresPuntos.push('#059669'); 
                            else if (num >= 85) coloresPuntos.push('#d97706'); 
                            else coloresPuntos.push('#dc2626'); 
                        } else {
                            valores.push(null);
                            coloresPuntos.push('#cbd5e1');
                        }
                    });
                }
            }

            if (typeof Chart === 'undefined') {
                return;
            }

            miGraficoICG = new Chart(ctx, {
                type: 'line',
                data: {
                    labels: etiquetas,
                    datasets: [
                        {
                            label: 'ICG (%)',
                            data: valores,
                            borderColor: '#2563eb', 
                            backgroundColor: 'rgba(37, 99, 235, 0.08)',
                            borderWidth: 3,
                            pointBackgroundColor: coloresPuntos,
                            pointBorderColor: '#ffffff',
                            pointBorderWidth: 2,
                            pointRadius: 6,
                            pointHoverRadius: 8,
                            fill: true,
                            tension: 0.2,
                            spanGaps: true,
                            order: 1
                        },
                        {
                            label: 'Pasible de sanción (< 85%)',
                            data: new Array(etiquetas.length).fill(85),
                            borderColor: '#e11d48',
                            borderWidth: 2,
                            borderDash: [6, 4],
                            pointRadius: 0,
                            pointHoverRadius: 0,
                            fill: false,
                            tension: 0,
                            order: 2
                        }
                    ]
                },
                options: {
                    responsive: true,
                    maintainAspectRatio: false,
                    plugins: { 
                        legend: { display: false },
                        tooltip: {
                            callbacks: {
                                label: function(context) {
                                    if (context.datasetIndex === 1) {
                                        return ' Pasible de sanción (< 85%)';
                                    }
                                    const v = context.parsed.y;
                                    return ` ICG: ${v !== null && v !== undefined ? v + '%' : 'S/D'}`;
                                }
                            }
                        }
                    },
                    scales: {
                        y: { beginAtZero: true, max: 100, grid: { color: '#f1f5f9' }, ticks: { stepSize: 20 } },
                        x: { grid: { display: false } }
                    }
                },
                plugins: [{
                    id: 'sancionLabelPlugin',
                    afterDatasetsDraw(chart) {
                        const { ctx: c, chartArea, scales: { y } } = chart;
                        if (!chartArea || !y) return;
                        const yPos = y.getPixelForValue(85);
                        if (yPos < chartArea.top || yPos > chartArea.bottom) return;

                        c.save();
                        c.font = 'bold 10px system-ui, sans-serif';
                        c.fillStyle = '#e11d48';
                        c.textAlign = 'right';
                        c.textBaseline = 'bottom';
                        c.fillText('85%', chartArea.right - 6, yPos - 3);
                        c.restore();
                    }
                }]
            });
        }

        function dibujarGraficosIci(metasNormales, ptColumns = [], aniosBaseNums = [1, 2, 3, 4, 5]) {
            const contenedorEps = document.getElementById('contenedor-graficos-ici-eps');
            const contenedorLoc = document.getElementById('contenedor-graficos-ici-localidad');
            if (!contenedorEps || !contenedorLoc) return;

            // Destruir instancias previas de gráficos para evitar colisiones y fugas de memoria
            if (misGraficosICI && misGraficosICI.length > 0) {
                misGraficosICI.forEach(g => {
                    if (g && typeof g.destroy === 'function') g.destroy();
                });
            }
            misGraficosICI = [];

            const metasEps = (metasNormales || []).filter(m => m.nivel !== 'Localidad');
            const metasLocalidad = (metasNormales || []).filter(m => m.nivel === 'Localidad');

            // Actualizar badges de conteo en cabeceras
            const badgeEps = document.getElementById('badge-conteo-eps-metas');
            if (badgeEps) badgeEps.innerText = `${metasEps.length} metas de EPS`;
            
            const badgeLoc = document.getElementById('badge-conteo-localidades');
            if (badgeLoc) badgeLoc.innerText = `${metasLocalidad.length} metas por localidad`;

            // 1. Renderizar Recuadro 1: Nivel Empresa Prestadora
            renderizarGrupoGraficosIci(metasEps, contenedorEps, 'eps', ptColumns, aniosBaseNums);

            // 2. Renderizar Recuadro 2: Nivel Localidad
            renderizarGrupoGraficosIci(metasLocalidad, contenedorLoc, 'loc', ptColumns, aniosBaseNums);
        }

        function renderizarGrupoGraficosIci(metas, contenedor, prefijo, ptColumns = [], aniosBaseNums = [1, 2, 3, 4, 5]) {
            if (!metas || metas.length === 0) {
                const mensaje = prefijo === 'loc'
                    ? 'No se registran metas de gestión desagregadas a nivel de localidad para el periodo y etapa seleccionados.'
                    : 'No hay metas de gestión disponibles a nivel de Empresa Prestadora en esta etapa.';
                contenedor.innerHTML = `<div class="col-span-full py-8 text-center text-slate-400 font-medium italic bg-slate-50/70 rounded-lg border border-slate-200">${mensaje}</div>`;
                return;
            }

            const nums = (Array.isArray(aniosBaseNums) && aniosBaseNums.length > 0) ? aniosBaseNums : [1, 2, 3, 4, 5];

            let htmlTarjetas = '';
            metas.forEach((meta, idx) => {
                const esLocalidad = meta.nivel === 'Localidad';
                const idMostrar = meta.id ? `Meta ${meta.id}` : (esLocalidad ? 'Localidad' : 'Meta');
                const badgeLocalidad = esLocalidad ? '<span class="px-1.5 py-0.5 rounded bg-amber-50 text-amber-700 text-[10px] font-bold border border-amber-200">Localidad</span>' : '';
                const badgeUnidad = (meta.unidad && meta.unidad !== '-') ? `<span class="px-1.5 py-0.5 rounded bg-slate-100 text-slate-600 text-[10px] font-semibold">${escaparHtml(meta.unidad)}</span>` : '';

                // Calcular último valor evaluado para badge de estado
                let ultimoValorValido = null;
                nums.forEach(i => {
                    const v = meta.ici[i];
                    if (v !== null && v !== undefined && v !== "" && v !== "-") {
                        const num = parseFloat(v);
                        if (!isNaN(num)) ultimoValorValido = num;
                    }
                });
                if (ptColumns && ptColumns.length > 0 && meta.ici_pt) {
                    ptColumns.forEach(pt => {
                        const v = meta.ici_pt[pt];
                        if (v !== null && v !== undefined && v !== "" && v !== "-") {
                            const num = parseFloat(v);
                            if (!isNaN(num)) ultimoValorValido = num;
                        }
                    });
                }

                let badgeEstado = '';
                if (ultimoValorValido !== null) {
                    if (ultimoValorValido >= 100) {
                        badgeEstado = `<span class="px-2 py-0.5 rounded-full text-[10px] font-bold bg-emerald-50 text-emerald-700 border border-emerald-200 shrink-0">ICI: ${formNum(ultimoValorValido)}%</span>`;
                    } else if (ultimoValorValido >= 80) {
                        badgeEstado = `<span class="px-2 py-0.5 rounded-full text-[10px] font-bold bg-amber-50 text-amber-700 border border-amber-200 shrink-0">ICI: ${formNum(ultimoValorValido)}%</span>`;
                    } else {
                        badgeEstado = `<span class="px-2 py-0.5 rounded-full text-[10px] font-bold bg-rose-50 text-rose-700 border border-rose-200 shrink-0">ICI: ${formNum(ultimoValorValido)}%</span>`;
                    }
                } else {
                    badgeEstado = `<span class="px-2 py-0.5 rounded-full text-[10px] font-medium bg-slate-100 text-slate-500 shrink-0">S/D</span>`;
                }

                const subtituloMetaPrincipal = (esLocalidad && meta.meta_principal && meta.meta_principal !== meta.descripcion)
                    ? `<div class="text-[11px] text-slate-500 font-semibold truncate mb-0.5" title="${escaparHtml(meta.meta_principal)}">${escaparHtml(meta.meta_principal)}</div>`
                    : '';

                htmlTarjetas += `
                    <div class="bg-white rounded-xl border border-slate-200 p-4 shadow-sm hover:shadow-md transition-shadow flex flex-col justify-between">
                        <div>
                            <div class="flex items-center justify-between gap-2 mb-2">
                                <div class="flex items-center gap-1.5 flex-wrap">
                                    <span class="px-2 py-0.5 rounded bg-[#002244] text-white text-[10px] font-bold tracking-wide">
                                        ${idMostrar}
                                    </span>
                                    ${badgeUnidad}
                                    ${badgeLocalidad}
                                </div>
                                ${badgeEstado}
                            </div>
                            ${subtituloMetaPrincipal}
                            <h3 class="text-xs font-bold text-slate-800 leading-snug line-clamp-2 min-h-[32px]" title="${escaparHtml(meta.descripcion)}">
                                ${escaparHtml(meta.descripcion)}
                            </h3>
                        </div>
                        <div class="relative w-full h-44 mt-2">
                            <canvas id="grafico-ici-${prefijo}-${idx}"></canvas>
                        </div>
                    </div>
                `;
            });

            contenedor.innerHTML = htmlTarjetas;

            if (typeof Chart === 'undefined') return;

            // Instanciar gráficos individuales
            metas.forEach((meta, idx) => {
                const canvasEl = document.getElementById(`grafico-ici-${prefijo}-${idx}`);
                if (!canvasEl) return;
                const ctx = canvasEl.getContext('2d');

                const etiquetas = nums.map(n => 'Año ' + n);
                let valores = new Array(nums.length).fill(null);
                let coloresPuntos = [];
                let maxNum = 100;

                nums.forEach((i, idxNum) => {
                    let val = meta.ici[i];
                    if (val !== null && val !== undefined && val !== "" && val !== "-") {
                        let num = parseFloat(val);
                        if (!isNaN(num)) {
                            valores[idxNum] = num;
                            if (num > maxNum) maxNum = num;
                            if (num >= 100) coloresPuntos.push('#059669');
                            else if (num >= 80) coloresPuntos.push('#d97706');
                            else coloresPuntos.push('#dc2626');
                        } else {
                            coloresPuntos.push('#cbd5e1');
                        }
                    } else {
                        coloresPuntos.push('#cbd5e1');
                    }
                });

                if (ptColumns && ptColumns.length > 0) {
                    ptColumns.forEach(pt => {
                        etiquetas.push(pt);
                        let val = meta.ici_pt ? meta.ici_pt[pt] : null;
                        if (val !== null && val !== undefined && val !== "" && val !== "-") {
                            let num = parseFloat(val);
                            if (!isNaN(num)) {
                                valores.push(num);
                                if (num > maxNum) maxNum = num;
                                if (num >= 100) coloresPuntos.push('#059669');
                                else if (num >= 80) coloresPuntos.push('#d97706');
                                else coloresPuntos.push('#dc2626');
                            } else {
                                valores.push(null);
                                coloresPuntos.push('#cbd5e1');
                            }
                        } else {
                            valores.push(null);
                            coloresPuntos.push('#cbd5e1');
                        }
                    });
                }

                const yMax = Math.max(110, Math.ceil((maxNum + 10) / 10) * 10);

                const chart = new Chart(ctx, {
                    type: 'line',
                    data: {
                        labels: etiquetas,
                        datasets: [
                            {
                                label: 'ICI (%)',
                                data: valores,
                                borderColor: prefijo === 'loc' ? '#0284c7' : '#2563eb',
                                backgroundColor: prefijo === 'loc' ? 'rgba(2, 132, 199, 0.08)' : 'rgba(37, 99, 235, 0.08)',
                                borderWidth: 2.5,
                                pointBackgroundColor: coloresPuntos,
                                pointBorderColor: '#ffffff',
                                pointBorderWidth: 2,
                                pointRadius: 5,
                                pointHoverRadius: 7,
                                fill: true,
                                tension: 0.2,
                                spanGaps: true,
                                order: 1
                            },
                            {
                                label: 'Pasible de sanción (< 80%)',
                                data: new Array(etiquetas.length).fill(80),
                                borderColor: '#ef4444',
                                borderWidth: 1.5,
                                borderDash: [6, 4],
                                pointRadius: 0,
                                pointHoverRadius: 0,
                                fill: false,
                                tension: 0,
                                order: 2
                            }
                        ]
                    },
                    options: {
                        responsive: true,
                        maintainAspectRatio: false,
                        plugins: {
                            legend: { display: false },
                            tooltip: {
                                callbacks: {
                                    label: function(context) {
                                        if (context.datasetIndex === 1) {
                                            return ' Pasible de sanción (< 80%)';
                                        }
                                        const v = context.parsed.y;
                                        return ` ICI: ${v !== null && v !== undefined ? v + '%' : 'S/D'}`;
                                    }
                                }
                            }
                        },
                        scales: {
                            y: {
                                beginAtZero: true,
                                max: yMax,
                                grid: { color: '#f1f5f9' },
                                ticks: {
                                    font: { size: 9 },
                                    callback: (val) => val + '%'
                                }
                            },
                            x: {
                                grid: { display: false },
                                ticks: { font: { size: 9 } }
                            }
                        }
                    },
                    plugins: [{
                        id: `limite80Plugin_${prefijo}_${idx}`,
                        afterDatasetsDraw(cInstance) {
                            const { ctx: c, chartArea, scales: { y } } = cInstance;
                            if (!chartArea || !y) return;
                            const yPos = y.getPixelForValue(80);
                            if (yPos < chartArea.top || yPos > chartArea.bottom) return;

                            c.save();
                            c.font = 'bold 9px system-ui, sans-serif';
                            c.fillStyle = '#ef4444';
                            c.textAlign = 'right';
                            c.textBaseline = 'bottom';
                            c.fillText('80%', chartArea.right - 4, yPos - 2);
                            c.restore();
                        }
                    }]
                });

                misGraficosICI.push(chart);
            });
        }


// =========================================================================
// COMPARADOR DE ETAPAS: Fiscalización -> Instrucción -> Decisión -> Recursos
// =========================================================================
const ORDEN_ETAPAS_COMP = [
    { key: 'FISCALIZACIÓN', label: 'Fiscalización' },
    { key: 'INSTRUCCIÓN', label: 'Instrucción' },
    { key: 'DECISIÓN', label: 'Decisión' },
    { key: 'RECONSIDERACIÓN', label: 'Reconsideración' },
    { key: 'APELACIÓN', label: 'Apelación' },
    { key: 'RESULTADO_ACTUAL', label: 'Resultado Actual' }
];

function abrirComparadorEtapas() {
    const modal = document.getElementById('modal-comparador-etapas');
    if (!modal) return;
    const epsSelect = document.getElementById('filtro-eps')?.value || '';
    const codEps = normalizarCodigoEps(epsSelect);
    const periodo = document.getElementById('filtro-periodo')?.value || '';
    const servicio = (codEps === '026' || codEps === '028')
        ? (document.getElementById('filtro-servicio-tablero')?.value || 'Agua y Saneamiento')
        : 'Agua y Saneamiento';

    const sub = document.getElementById('comp-subtitulo');
    if (sub) {
        const nom = (indiceGlobalPorEps.get(codEps)?.Nombre_EPS) || epsSelect;
        sub.textContent = `${codEps}. ${nom} • ${periodo}${(codEps === '026' || codEps === '028') ? ' • ' + servicio : ''}`;
    }

    const base = indiceGlobalPorEpsPeriodo.get(`${codEps}|${periodo}`) || [];
    const datos = (codEps === '026' || codEps === '028')
        ? base.filter(d => (d.Tipo_Servicio || 'Agua y Saneamiento') === servicio)
        : base;

    const aniosSet = new Set();
    datos.forEach(d => {
        const a = String(d.Año_Regulatorio || '').trim();
        if (a && a !== 'Año Base' && a !== 'Acumulado') aniosSet.add(a);
    });
    const ordenAnio = (a) => {
        const mPt = String(a).match(/PT\s*(\d+)/i);
        if (mPt) return 100 + parseInt(mPt[1], 10);
        const m = String(a).match(/(\d+)/);
        return m ? parseInt(m[1], 10) : 99;
    };
    const anios = Array.from(aniosSet).sort((a, b) => ordenAnio(a) - ordenAnio(b));
    const selAnio = document.getElementById('comp-select-anio');
    if (selAnio) {
        const prev = selAnio.value;
        selAnio.innerHTML = anios.map(a => `<option value="${escaparHtml(a)}">${escaparHtml(a)}</option>`).join('');
        if (anios.includes(prev)) selAnio.value = prev;
    }

    modal.classList.remove('hidden');
    modal.classList.add('flex');
    renderizarComparadorEtapas();
    const closeBtn = modal.querySelector('button');
    if (closeBtn) closeBtn.focus();
}

function cerrarComparadorEtapas() {
    const modal = document.getElementById('modal-comparador-etapas');
    if (!modal) return;
    modal.classList.add('hidden');
    modal.classList.remove('flex');
}

function renderizarComparadorEtapas() {
    const thead = document.getElementById('comp-tabla-head');
    const tbody = document.getElementById('comp-tabla-body');
    const resumenEl = document.getElementById('comp-resumen');
    if (!thead || !tbody) return;

    const epsSelect = document.getElementById('filtro-eps')?.value || '';
    const codEps = normalizarCodigoEps(epsSelect);
    const periodo = document.getElementById('filtro-periodo')?.value || '';
    const anio = document.getElementById('comp-select-anio')?.value || '';
    const soloCambios = Boolean(document.getElementById('comp-solo-cambios')?.checked);
    const servicio = (codEps === '026' || codEps === '028')
        ? (document.getElementById('filtro-servicio-tablero')?.value || 'Agua y Saneamiento')
        : 'Agua y Saneamiento';

    const base = indiceGlobalPorEpsPeriodo.get(`${codEps}|${periodo}`) || [];
    const datos = base.filter(d => {
        if ((codEps === '026' || codEps === '028') && (d.Tipo_Servicio || 'Agua y Saneamiento') !== servicio) return false;
        return String(d.Año_Regulatorio || '').trim() === anio;
    });

    const etapasPresentes = ORDEN_ETAPAS_COMP.filter(e =>
        datos.some(d => d.Etapa === e.key && d.ICI !== null && d.ICI !== undefined && String(d.ICI).trim() !== '' && String(d.ICI).trim() !== '-')
    );

    if (etapasPresentes.length === 0) {
        thead.innerHTML = '<tr><th class="text-left px-3">Meta</th></tr>';
        tbody.innerHTML = '<tr><td class="text-center py-8 text-slate-400 italic">No hay datos de ICI registrados para este año regulatorio.</td></tr>';
        if (resumenEl) resumenEl.textContent = '0 metas';
        return;
    }

    const metasMap = new Map();
    datos.forEach(d => {
        const idM = String(d.ID_Meta_General || '').trim();
        const desc = String(d.Descripcion_Especifica || d.Meta_Principal || '').trim();
        const esIcg = idM.toUpperCase() === 'ICG';
        const clave = esIcg ? '__ICG__' : `${idM}|${d.Nivel_Evaluacion || ''}|${desc}`;
        if (!metasMap.has(clave)) {
            metasMap.set(clave, { id: idM, desc, nivel: d.Nivel_Evaluacion || 'EPS', esIcg, etapas: {} });
        }
        if (d.ICI !== null && d.ICI !== undefined && String(d.ICI).trim() !== '' && String(d.ICI).trim() !== '-') {
            const num = parseFloat(d.ICI);
            metasMap.get(clave).etapas[d.Etapa] = isNaN(num) ? d.ICI : num;
        }
    });

    const filas = Array.from(metasMap.values()).sort((a, b) => {
        if (a.esIcg !== b.esIcg) return a.esIcg ? 1 : -1;
        return (parseInt(a.id, 10) || 999) - (parseInt(b.id, 10) || 999);
    });

    let thHtml = '<tr><th class="w-12 text-center">N°</th><th class="text-left px-3 min-w-[240px]">Meta de gestión / Localidad</th>';
    etapasPresentes.forEach(e => {
        const cls = e.key === 'RESULTADO_ACTUAL' ? 'bg-[#001833] text-amber-200' : '';
        thHtml += `<th class="w-28 text-center ${cls}">${e.label}</th>`;
    });
    thHtml += '<th class="w-24 text-center bg-[#002244] text-sky-200">Variación (Δ)</th></tr>';
    thead.innerHTML = thHtml;

    let cambiadas = 0;
    let visibles = 0;
    let tbHtml = '';

    filas.forEach(m => {
        const valIni = etapasPresentes.map(e => m.etapas[e.key]).find(v => typeof v === 'number');
        const valFin = typeof m.etapas.RESULTADO_ACTUAL === 'number'
            ? m.etapas.RESULTADO_ACTUAL
            : [...etapasPresentes].reverse().map(e => m.etapas[e.key]).find(v => typeof v === 'number');
        const delta = (typeof valIni === 'number' && typeof valFin === 'number') ? Number((valFin - valIni).toFixed(2)) : null;
        const huboCambio = delta !== null && Math.abs(delta) >= 0.01;
        if (huboCambio) cambiadas++;
        if (soloCambios && !huboCambio && !m.esIcg) return;
        visibles++;

        const rowCls = m.esIcg ? 'icg-row' : (huboCambio ? 'bg-amber-50/40' : '');
        tbHtml += `<tr class="${rowCls}">`;
        tbHtml += `<td class="text-center font-bold">${m.esIcg ? 'ICG' : escaparHtml(m.id)}</td>`;
        tbHtml += `<td class="px-3 ${m.nivel === 'Localidad' ? 'pl-6 italic text-slate-600' : 'font-semibold'}">${escaparHtml(m.desc)}</td>`;
        etapasPresentes.forEach(e => {
            const v = m.etapas[e.key];
            if (typeof v === 'number') {
                const clsColor = m.esIcg ? '' : obtenerColorIci(v);
                tbHtml += `<td class="text-center ${clsColor}">${v.toFixed(2)}%</td>`;
            } else {
                tbHtml += `<td class="text-center text-slate-300">-</td>`;
            }
        });
        if (delta === null) {
            tbHtml += `<td class="text-center text-slate-300">-</td>`;
        } else if (Math.abs(delta) < 0.01) {
            tbHtml += `<td class="text-center text-slate-500 font-semibold">0.00</td>`;
        } else if (delta > 0) {
            tbHtml += `<td class="text-center font-black ${m.esIcg ? 'text-emerald-300' : 'text-emerald-700'}">+${delta.toFixed(2)}</td>`;
        } else {
            tbHtml += `<td class="text-center font-black ${m.esIcg ? 'text-rose-300' : 'text-rose-700'}">${delta.toFixed(2)}</td>`;
        }
        tbHtml += '</tr>';
    });

    if (visibles === 0) {
        tbHtml = `<tr><td colspan="${etapasPresentes.length + 3}" class="text-center py-8 text-slate-400 italic">No se registraron variaciones de ICI entre etapas en este año.</td></tr>`;
    }
    tbody.innerHTML = tbHtml;
    if (resumenEl) {
        resumenEl.textContent = `${visibles} metas mostradas • ${cambiadas} con variación entre etapas`;
    }
}
