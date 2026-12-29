// =========================================================================
// MÓDULO REPORTES: Generador dinámico ICG pivoteado por etapas
// =========================================================================
        function dibujarOpcionesColumnas() {
            const contenedor = document.getElementById('contenedor-columnas');
            let html = '';
            TODAS_LAS_COLUMNAS.forEach((col, idx) => {
                html += `
                    <label class="flex items-center cursor-pointer mb-2 hover:bg-[#003366] p-1 rounded transition-colors">
                        <div class="relative">
                            <input type="checkbox" id="chk-col-${idx}" class="sr-only toggle-checkbox" ${col.activa ? 'checked' : ''} onchange="toggleColumna(${idx})">
                            <div class="block bg-gray-600 w-8 h-5 rounded-full toggle-label transition-colors"></div>
                            <div class="dot absolute left-1 top-1 bg-white w-3 h-3 rounded-full transition transform ${col.activa ? 'translate-x-3' : ''}"></div>
                        </div>
                        <div class="ml-3 text-gray-300 font-medium select-none text-xs">${col.nombre}</div>
                    </label>
                `;
            });
            contenedor.innerHTML = html;
        }

        function toggleColumna(idx) {
            TODAS_LAS_COLUMNAS[idx].activa = !TODAS_LAS_COLUMNAS[idx].activa;
            const dot = document.querySelector(`#chk-col-${idx}`).parentElement.querySelector('.dot');
            if (TODAS_LAS_COLUMNAS[idx].activa) {
                dot.classList.add('translate-x-3');
            } else {
                dot.classList.remove('translate-x-3');
            }
            generarReporte();
        }

        function formatearIcgReporte(val) {
            if (val === null || val === undefined || val === '' || val === '-') return '';
            const num = Number(val);
            if (!isNaN(num)) {
                return num.toFixed(2);
            }
            return String(val).trim();
        }

        function obtenerDatosFiltradosReporte() {
            const epsSeleccionadas = dropdownEpsReportesInstance ? dropdownEpsReportesInstance.getValores() : [];
            const deptosSeleccionados = dropdownDeptoReportesInstance ? dropdownDeptoReportesInstance.getValores() : [];
            const filtroPeriodo = document.getElementById('rep-filtro-periodo') ? document.getElementById('rep-filtro-periodo').value : 'TODOS';

            const setEps = new Set(epsSeleccionadas);
            const setDeptos = new Set(deptosSeleccionados.map(d => d.toLowerCase()));

            const mapaEtapaCol = {
                'FISCALIZACIÓN': 'ICG_FISCALIZACION',
                'INSTRUCCIÓN': 'ICG_INSTRUCCION',
                'DECISIÓN': 'ICG_DECISION',
                'RECONSIDERACIÓN': 'ICG_RECONSIDERACION',
                'APELACIÓN': 'ICG_APELACION',
                'RESULTADO_ACTUAL': 'ICG_RESULTADO_ACTUAL'
            };

            const pivotMap = new Map();
            const fuenteIcg = (registrosIcgGlobal && registrosIcgGlobal.length > 0) ? registrosIcgGlobal : db_global;

            fuenteIcg.forEach(fila => {
                // Orientado exclusivamente al Índice de Cumplimiento Global (ICG)
                const idMeta = String(fila.ID_Meta_General || '').trim().toUpperCase();
                const metaPrinc = String(fila.Meta_Principal || '').trim().toUpperCase();
                const esIcg = idMeta === 'ICG' || metaPrinc.includes('ÍNDICE DE CUMPLIMIENTO GLOBAL') || metaPrinc.includes('INDICE DE CUMPLIMIENTO GLOBAL');
                if (!esIcg) return;

                const anio = String(fila.Año_Regulatorio || '').trim();
                if (!anio || anio === 'Año Base' || anio === 'Acumulado') return;

                const nombreEps = String(fila.Nombre_EPS || '').trim();
                const codFila = normalizarCodigoEps(fila.Cod_EP);
                const etiquetaEps = `${codFila}. ${nombreEps}`;
                const depto = String(fila.Departamento || '').toLowerCase().trim();
                const periodo = String(fila.Periodo_Regulatorio || '').trim();

                // 1. Filtro Empresa Prestadora
                const cumpleEps = setEps.size === 0 || setEps.has(etiquetaEps) || setEps.has(nombreEps) || setEps.has(codFila);
                if (!cumpleEps) return;

                // 2. Filtro Departamento
                const cumpleDepto = setDeptos.size === 0 || setDeptos.has(depto);
                if (!cumpleDepto) return;

                // 3. Filtro Periodo Regulatorio
                const cumplePeriodo = filtroPeriodo === 'TODOS' || periodo === filtroPeriodo;
                if (!cumplePeriodo) return;

                const servicio = String(fila.Tipo_Servicio || 'Agua y Saneamiento').trim();
                const clave = `${codFila}|${periodo}|${servicio}|${anio}`;

                if (!pivotMap.has(clave)) {
                    pivotMap.set(clave, {
                        Cod_EP: fila.Cod_EP,
                        _codNum: parseInt(codFila, 10) || 0,
                        Nombre_EPS: nombreEps,
                        Departamento: fila.Departamento || '',
                        Tamano_EPS: fila.Tamano_EPS || '',
                        Tipo_Servicio: servicio,
                        Periodo_Regulatorio: periodo,
                        Año_Regulatorio: anio,
                        ICG_FISCALIZACION: null,
                        ICG_INSTRUCCION: null,
                        ICG_DECISION: null,
                        ICG_RECONSIDERACION: null,
                        ICG_APELACION: null,
                        ICG_RESULTADO_ACTUAL: null,
                        _tieneAlgunIcg: false
                    });
                }

                const reg = pivotMap.get(clave);
                const colEtapa = mapaEtapaCol[fila.Etapa];
                if (colEtapa && fila.ICI !== null && fila.ICI !== undefined && String(fila.ICI).trim() !== '' && String(fila.ICI).trim() !== '-') {
                    reg[colEtapa] = fila.ICI;
                    reg._tieneAlgunIcg = true;
                }
            });

            const ordenPeriodos = { 'I PR': 1, 'II PR': 2, 'III PR': 3, 'IV PR': 4, 'V PR': 5 };
            const ordenAnio = (a) => {
                const s = String(a || '').toUpperCase();
                const mPt = s.match(/PT\s*(\d+)/);
                if (mPt) return 100 + parseInt(mPt[1], 10);
                const m = s.match(/(\d+)/);
                return m ? parseInt(m[1], 10) : 99;
            };

            return Array.from(pivotMap.values())
                .filter(r => r._tieneAlgunIcg)
                .sort((a, b) => {
                    if (a._codNum !== b._codNum) return a._codNum - b._codNum;
                    const pa = ordenPeriodos[a.Periodo_Regulatorio] || 99;
                    const pb = ordenPeriodos[b.Periodo_Regulatorio] || 99;
                    if (pa !== pb) return pa - pb;
                    if (a.Tipo_Servicio !== b.Tipo_Servicio) return a.Tipo_Servicio.localeCompare(b.Tipo_Servicio, 'es');
                    return ordenAnio(a.Año_Regulatorio) - ordenAnio(b.Año_Regulatorio);
                });
        }

        const collatorReporte = new Intl.Collator('es', { numeric: true, sensitivity: 'base' });
        let estadoOrdenReporte = { colId: null, dir: 'ascending' };

        function obtenerValorOrdenReporte(fila, colId) {
            if (colId === 'Cod_EP') return parseInt(normalizarCodigoEps(fila.Cod_EP), 10) || 0;
            if (colId === 'Quinquenio') return obtenerQuinquenioFila(fila) || '';
            if (colId === 'Rango_Anio') return obtenerRangoAnioFila(fila) || '';
            if (colId === 'Informe_Etapa' || colId === 'Informe_Etapa_Link') {
                return obtenerInformesDelAnio(fila).map(d => d.texto).join(' ');
            }
            return fila[colId];
        }

        function ordenarPorColumnaReporte(colId) {
            if (estadoOrdenReporte.colId === colId) {
                estadoOrdenReporte.dir = estadoOrdenReporte.dir === 'ascending' ? 'descending' : 'ascending';
            } else {
                estadoOrdenReporte.colId = colId;
                estadoOrdenReporte.dir = 'ascending';
            }
            generarReporte();
            const btnActivo = document.querySelector(`#rep-tabla-head th[data-col-id="${colId}"] > button.sort-btn`);
            if (btnActivo) btnActivo.focus();
            const statusEl = document.getElementById('rep-sort-status');
            if (statusEl && btnActivo) {
                const dirTexto = estadoOrdenReporte.dir === 'ascending' ? 'ascendente' : 'descendente';
                statusEl.textContent = `Ordenado por ${btnActivo.textContent.trim()}, ${dirTexto}.`;
            }
        }

        function generarReporte() {
            const rawData = obtenerDatosFiltradosReporte();
            const queryRapida = (document.getElementById('rep-busqueda-rapida')?.value || '').trim().toLowerCase();
            let dataFiltrada = !queryRapida ? rawData : rawData.filter(fila => {
                const cod = normalizarCodigoEps(fila.Cod_EP);
                const quinq = obtenerQuinquenioFila(fila);
                const rango = obtenerRangoAnioFila(fila);
                const docs = obtenerInformesDelAnio(fila).map(d => d.texto).join(' ');
                const blob = `${cod} ${fila.Nombre_EPS || ''} ${fila.Departamento || ''} ${fila.Periodo_Regulatorio || ''} ${fila.Año_Regulatorio || ''} ${quinq} ${rango} ${docs}`.toLowerCase();
                return blob.includes(queryRapida);
            });

            const colsActivas = TODAS_LAS_COLUMNAS.filter(c => c.activa);

            if (estadoOrdenReporte.colId) {
                const colObj = colsActivas.find(c => c.id === estadoOrdenReporte.colId);
                if (colObj) {
                    const esNum = colObj.esEtapaIcg || colObj.id === 'Cod_EP';
                    const factor = estadoOrdenReporte.dir === 'ascending' ? 1 : -1;
                    dataFiltrada = [...dataFiltrada].sort((a, b) => {
                        const va = obtenerValorOrdenReporte(a, colObj.id);
                        const vb = obtenerValorOrdenReporte(b, colObj.id);
                        const aVacio = va === null || va === undefined || va === '' || va === '-';
                        const bVacio = vb === null || vb === undefined || vb === '' || vb === '-';
                        if (aVacio && bVacio) return 0;
                        if (aVacio) return 1;
                        if (bVacio) return -1;
                        if (esNum) {
                            return factor * (Number(va) - Number(vb));
                        }
                        return factor * collatorReporte.compare(String(va), String(vb));
                    });
                }
            }

            const thead = document.getElementById('rep-tabla-head');
            let thHtml = '<tr>';
            colsActivas.forEach(col => {
                const alignCls = (col.esEtapaIcg || col.id === 'Cod_EP' || col.id === 'Quinquenio' || col.id === 'Año_Regulatorio' || col.id === 'Rango_Anio') ? 'text-center justify-center' : '';
                const extraCls = col.id === 'ICG_RESULTADO_ACTUAL' ? 'bg-[#002244] text-amber-200' : '';
                const esActiva = estadoOrdenReporte.colId === col.id;
                const ariaSortAttr = esActiva ? ` aria-sort="${estadoOrdenReporte.dir}"` : '';
                const dataType = (col.esEtapaIcg || col.id === 'Cod_EP') ? 'number' : 'text';
                thHtml += `<th scope="col" data-col-id="${col.id}" data-type="${dataType}"${ariaSortAttr} class="${extraCls} whitespace-nowrap"><button type="button" class="sort-btn ${alignCls}" aria-description="Ordenable" onclick="ordenarPorColumnaReporte('${col.id}')">${col.nombre}</button></th>`;
            });
            thHtml += '</tr>';
            thead.innerHTML = thHtml;

            const tbody = document.getElementById('rep-tabla-body');
            const LIMITE_VISUAL = 1000;
            let tbHtml = '';

            if (dataFiltrada.length === 0) {
                tbHtml = `<tr><td colspan="${colsActivas.length}" class="text-center py-8 text-gray-500 italic">No se encontraron registros de ICG con esos filtros.</td></tr>`;
            } else {
                const dataMostrar = dataFiltrada.slice(0, LIMITE_VISUAL);
                dataMostrar.forEach(fila => {
                    tbHtml += '<tr>';
                    colsActivas.forEach(col => {
                        let cellHtml = '';
                        let tdClass = '';
                        
                        if (col.id === 'Informe_Etapa') {
                            const docs = obtenerInformesDelAnio(fila);
                            if (docs.length === 0) {
                                cellHtml = '<span class="text-gray-400 font-mono text-xs">-</span>';
                            } else {
                                cellHtml = `<div class="flex flex-col gap-1.5 py-0.5 text-left min-w-[230px]">` +
                                    docs.map(doc => {
                                        const lineas = doc.texto.split('\n').map(l => escaparHtml(l.trim())).filter(Boolean).join('<br>');
                                        if (doc.link && doc.link.startsWith('http')) {
                                            return `<a href="${doc.link}" target="_blank" rel="noopener noreferrer" 
                                                       class="inline-flex items-center gap-1.5 px-2 py-1 bg-blue-50 hover:bg-blue-100 text-blue-700 hover:text-blue-900 border border-blue-200/80 rounded text-[11px] font-bold transition shadow-sm group leading-tight" 
                                                       title="${escaparHtml(doc.texto)}">
                                                        <span class="text-xs shrink-0">📄</span>
                                                        <span class="break-words">${lineas}</span>
                                                        <span class="text-[10px] text-blue-400 group-hover:text-blue-700 shrink-0">↗</span>
                                                    </a>`;
                                        } else {
                                            return `<div class="px-2 py-1 bg-slate-50 text-slate-700 border border-slate-200 rounded text-[11px] font-medium leading-tight break-words">
                                                        📄 ${lineas}
                                                    </div>`;
                                        }
                                    }).join('') +
                                `</div>`;
                            }
                        } else if (col.id === 'Informe_Etapa_Link') {
                            const docs = obtenerInformesDelAnio(fila);
                            const docsConLink = docs.filter(d => d.link && d.link.startsWith('http'));
                            if (docsConLink.length === 0) {
                                cellHtml = '<span class="text-gray-400 font-mono text-xs">-</span>';
                            } else {
                                cellHtml = `<div class="flex flex-col gap-1 py-0.5 text-left">` +
                                    docsConLink.map(d => `
                                        <a href="${d.link}" target="_blank" rel="noopener noreferrer" 
                                           class="text-blue-600 hover:text-blue-800 underline font-semibold text-xs inline-flex items-center gap-1">
                                            🔗 ${escaparHtml(d.etapa)} ↗
                                        </a>
                                    `).join('') +
                                `</div>`;
                            }
                        } else if (col.id === 'Quinquenio') {
                            tdClass = 'text-center';
                            const quinq = obtenerQuinquenioFila(fila);
                            if (!quinq || quinq === '-') {
                                cellHtml = '<span class="text-gray-400 font-mono text-xs">-</span>';
                            } else {
                                cellHtml = `<span class="inline-block px-2 py-0.5 rounded-full bg-blue-50 text-blue-800 border border-blue-200/80 text-[11px] font-bold whitespace-nowrap">${escaparHtml(quinq)}</span>`;
                            }
                        } else if (col.id === 'Rango_Anio') {
                            tdClass = 'text-center';
                            const rangoAn = obtenerRangoAnioFila(fila);
                            if (!rangoAn || rangoAn === '-') {
                                cellHtml = '<span class="text-gray-400 font-mono text-xs">-</span>';
                            } else {
                                cellHtml = `<span class="inline-block font-semibold text-slate-600 text-[11px] bg-white px-2 py-0.5 rounded border border-slate-200/80 shadow-sm whitespace-nowrap">${escaparHtml(rangoAn)}</span>`;
                            }
                        } else if (col.esEtapaIcg) {
                            const valFmt = formatearIcgReporte(fila[col.id]);
                            const esActual = col.id === 'ICG_RESULTADO_ACTUAL';
                            tdClass = `text-center tabular-nums whitespace-nowrap ${esActual ? 'bg-blue-50/50 font-extrabold text-[#003366]' : 'font-semibold text-slate-700'}`;
                            cellHtml = valFmt ? escaparHtml(valFmt) : '<span class="text-slate-300">-</span>';
                        } else {
                            if (col.id === 'Cod_EP' || col.id === 'Año_Regulatorio' || col.id === 'Periodo_Regulatorio') {
                                tdClass = 'text-center whitespace-nowrap';
                            }
                            let valor = fila[col.id];
                            if (valor === null || valor === undefined || valor === "") valor = '-';
                            cellHtml = escaparHtml(valor);
                        }
                        
                        tbHtml += `<td class="${tdClass}">${cellHtml}</td>`;
                    });
                    tbHtml += '</tr>';
                });

                if (dataFiltrada.length > LIMITE_VISUAL) {
                    tbHtml += `<tr><td colspan="${colsActivas.length}" class="text-center py-4 bg-yellow-50 text-yellow-700 text-xs font-bold border-t border-yellow-200">
                        Mostrando ${LIMITE_VISUAL} filas por rendimiento. Se encontraron ${dataFiltrada.length} en total. Exporta a Excel para ver el 100%.
                    </td></tr>`;
                }
            }

            tbody.innerHTML = tbHtml;
            document.getElementById('rep-contador').innerText = `Mostrando ${dataFiltrada.length} registros de ICG`;
        }

        function exportarReportesExcel() {
            const dataExportar = obtenerDatosFiltradosReporte();

            if (dataExportar.length === 0) {
                const mensajeError = document.getElementById('rep-contador');
                if (mensajeError) {
                    mensajeError.innerText = "No hay datos para exportar con los filtros actuales.";
                }
                mostrarToast("No hay datos para exportar con los filtros actuales.", "warning");
                return;
            }

            const colsActivas = TODAS_LAS_COLUMNAS.filter(c => c.activa);
            const cabeceras = colsActivas.map(c => c.nombre);
            const filasExcel = [cabeceras];

            dataExportar.forEach(fila => {
                let filaDatos = colsActivas.map(col => {
                    if (col.id === 'Informe_Etapa') {
                        const docs = obtenerInformesDelAnio(fila);
                        if (docs.length === 0) return '';
                        return docs.map(d => d.texto.trim()).join("\n");
                    } else if (col.id === 'Informe_Etapa_Link') {
                        const docs = obtenerInformesDelAnio(fila);
                        const links = docs.filter(d => d.link && d.link.startsWith('http')).map(d => d.link);
                        if (links.length === 0) return '';
                        return links.join("\n");
                    } else if (col.id === 'Quinquenio') {
                        const q = obtenerQuinquenioFila(fila);
                        return (!q || q === '-') ? '' : q;
                    } else if (col.id === 'Rango_Anio') {
                        const r = obtenerRangoAnioFila(fila);
                        return (!r || r === '-') ? '' : r;
                    } else if (col.esEtapaIcg) {
                        const val = fila[col.id];
                        if (val === null || val === undefined || val === '' || val === '-') return '';
                        const n = Number(val);
                        return !isNaN(n) ? Number(n.toFixed(2)) : String(val).trim();
                    } else {
                        let valor = fila[col.id];
                        if (valor === null || valor === undefined || valor === '') return '';
                        if (typeof valor === 'number') return valor;
                        if (col.id === 'Cod_EP') {
                            const n = parseInt(String(valor).replace(/\D/g, ''), 10);
                            return !isNaN(n) ? n : valor;
                        }
                        return valor;
                    }
                });
                filasExcel.push(filaDatos);
            });

            const fecha = new Date().toISOString().slice(0, 10).replace(/-/g, "");

            if (typeof XLSX !== 'undefined') {
                const ws = XLSX.utils.aoa_to_sheet(filasExcel);

                // Combinar celdas verticalmente para columnas de EPS (Cód EPS, Nombre EPS, Depto, Tamaño)
                // y de Periodo (Rango Periodo, Periodo, Tipo de Servicio) cuando coinciden consecutivamente
                const merges = [];
                const colsNivelEps = new Set(['Cod_EP', 'Nombre_EPS', 'Departamento', 'Tamano_EPS']);
                const colsNivelPeriodo = new Set(['Quinquenio', 'Periodo_Regulatorio', 'Tipo_Servicio']);

                colsActivas.forEach((col, colIdx) => {
                    const esNivelEps = colsNivelEps.has(col.id);
                    const esNivelPeriodo = colsNivelPeriodo.has(col.id);
                    if (!esNivelEps && !esNivelPeriodo) return;

                    let inicio = 1; // fila 1 en hoja (fila 0 es cabecera)
                    while (inicio <= dataExportar.length) {
                        const fIni = dataExportar[inicio - 1];
                        const codIni = normalizarCodigoEps(fIni.Cod_EP);
                        const valIni = filasExcel[inicio][colIdx];
                        const keyIni = esNivelEps
                            ? codIni
                            : `${codIni}|${fIni.Periodo_Regulatorio || ''}|${fIni.Tipo_Servicio || ''}|${valIni}`;

                        let fin = inicio;
                        while (fin + 1 <= dataExportar.length) {
                            const fSig = dataExportar[fin];
                            const codSig = normalizarCodigoEps(fSig.Cod_EP);
                            const valSig = filasExcel[fin + 1][colIdx];
                            const keySig = esNivelEps
                                ? codSig
                                : `${codSig}|${fSig.Periodo_Regulatorio || ''}|${fSig.Tipo_Servicio || ''}|${valSig}`;
                            if (keySig === keyIni && valIni !== '' && valIni !== null && valIni !== undefined) {
                                fin++;
                            } else {
                                break;
                            }
                        }

                        if (fin > inicio) {
                            merges.push({ s: { r: inicio, c: colIdx }, e: { r: fin, c: colIdx } });
                        }
                        inicio = fin + 1;
                    }
                });

                if (merges.length > 0) {
                    ws['!merges'] = merges;
                }

                // Aplicar estilos profesionales (cabecera azul SUNASS, bordes y centrado vertical en celdas combinadas)
                const bordeFino = { style: "thin", color: { rgb: "94A3B8" } };
                const bordes = { top: bordeFino, bottom: bordeFino, left: bordeFino, right: bordeFino };
                const colsCentradas = new Set(['Cod_EP', 'Nombre_EPS', 'Quinquenio', 'Periodo_Regulatorio', 'Rango_Anio', 'Departamento', 'Tamano_EPS', 'Tipo_Servicio']);

                for (let r = 0; r < filasExcel.length; r++) {
                    for (let c = 0; c < colsActivas.length; c++) {
                        const ref = XLSX.utils.encode_cell({ r, c });
                        if (!ws[ref]) ws[ref] = { t: 's', v: '' };
                        const col = colsActivas[c];
                        if (r === 0) {
                            ws[ref].s = {
                                font: { name: "Calibri", sz: 11, bold: true, color: { rgb: "FFFFFF" } },
                                fill: { fgColor: { rgb: "003366" } },
                                alignment: { horizontal: "center", vertical: "center", wrapText: true },
                                border: bordes
                            };
                        } else {
                            const esCentrado = colsCentradas.has(col.id) || col.esEtapaIcg;
                            ws[ref].s = {
                                font: { name: "Calibri", sz: 10, bold: col.id === 'ICG_RESULTADO_ACTUAL', color: { rgb: "0F172A" } },
                                alignment: { horizontal: esCentrado ? "center" : "left", vertical: "center", wrapText: true },
                                border: bordes
                            };
                            if (col.esEtapaIcg && typeof ws[ref].v === 'number') {
                                ws[ref].z = '0.00';
                            }
                        }
                    }
                }

                // Ajustar anchos automáticos de columnas
                const colWidths = cabeceras.map((cab, colIdx) => {
                    let maxLen = cab.length;
                    for (let r = 1; r < Math.min(filasExcel.length, 150); r++) {
                        const val = filasExcel[r][colIdx];
                        if (val !== undefined && val !== null) {
                            const lines = String(val).split('\n');
                            lines.forEach(l => { if (l.length > maxLen) maxLen = l.length; });
                        }
                    }
                    return { wch: Math.min(Math.max(maxLen + 3, 12), 52) };
                });
                ws['!cols'] = colWidths;

                const wb = XLSX.utils.book_new();
                XLSX.utils.book_append_sheet(wb, ws, "Reporte_ICG_SUNASS");
                XLSX.writeFile(wb, `Reporte_ICG_SUNASS_${fecha}.xlsx`);
                if (typeof mostrarToast === 'function') {
                    mostrarToast(`Excel exportado (${dataExportar.length} registros).`, 'success');
                }
            } else {
                // Fallback CSV con UTF-8 BOM
                let csvContent = "\uFEFF";
                csvContent += cabeceras.map(c => `"${c}"`).join(";") + "\n";
                for (let i = 1; i < filasExcel.length; i++) {
                    csvContent += filasExcel[i].map(v => `"${String(v !== undefined && v !== null ? v : '').replace(/"/g, '""')}"`).join(";") + "\n";
                }
                const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
                const link = document.createElement("a");
                link.setAttribute("href", URL.createObjectURL(blob));
                link.setAttribute("download", `Reporte_ICG_SUNASS_${fecha}.csv`);
                link.style.visibility = 'hidden';
                document.body.appendChild(link);
                link.click();
                document.body.removeChild(link);
            }
        }


        // Mantener compatibilidad por si se invoca exportarCSV()
        const exportarCSV = exportarReportesExcel;
