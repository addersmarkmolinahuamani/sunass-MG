// =========================================================================
// MÓDULOS DOCUMENTALES: Estudios Tarifarios, RCD y Matriz de Informes
// =========================================================================
        // MÓDULO 1: ESTUDIOS TARIFARIOS (CONTROLADOR Y RENDERIZADOR DE MATRIZ)
        // =========================================================================

        function inicializarFiltrosEstudios() {
            if (typeof db_estudios_tarifarios === 'undefined' || !db_estudios_tarifarios.length) return;

            // 1. Inicializar Dropdown PowerBI de Empresas Prestadoras (Estudios Tarifarios)
            const epsMap = new Map();
            db_estudios_tarifarios.forEach(item => {
                const cod = String(item.cod_ep || '').padStart(3, '0');
                if (!epsMap.has(cod)) {
                    epsMap.set(cod, {
                        value: cod,
                        label: `${cod}. ${item.ep}`,
                        searchText: `${cod} ${item.ep}`
                    });
                }
            });
            const opcionesEstudiosEps = Array.from(epsMap.values()).sort((a, b) => parseInt(a.value, 10) - parseInt(b.value, 10));

            dropdownEpsEstudiosInstance = crearDropdownPowerBI({
                idContenedor: 'contenedor-filtro-eps-estudios',
                idTrigger: 'btn-trigger-eps-estudios',
                idLabel: 'lbl-trigger-eps-estudios',
                idArrow: 'arrow-trigger-eps-estudios',
                idMenu: 'menu-dropdown-eps-estudios',
                idInput: 'input-buscar-eps-estudios',
                idBtnLimpiar: 'btn-limpiar-eps-estudios',
                idLista: 'lista-opciones-eps-estudios',
                opciones: opcionesEstudiosEps,
                esMultiple: true,
                permitirTodas: true,
                textoTodas: "Todas",
                valorInicial: [],
                onSelect: () => {
                    renderizarMatrizEstudios();
                }
            });

            // 4. Inicializar Dropdown PowerBI de Periodo Regulatorio (Estudios Tarifarios)
            const ordenRomanosEstudios = ['I PR', 'II PR', 'III PR', 'IV PR', 'V PR'];
            const periodosSetEstudios = new Set();
            db_estudios_tarifarios.forEach(item => {
                const pBase = normalizarPeriodoBaseDoc(item.periodo);
                if (pBase) periodosSetEstudios.add(pBase);
            });
            const opcionesPeriodoEstudios = ordenRomanosEstudios
                .filter(p => periodosSetEstudios.has(p) || p === 'V PR')
                .map(p => ({ value: p, label: p, searchText: p }));

            dropdownPeriodoEstudiosInstance = crearDropdownPowerBI({
                idContenedor: 'contenedor-filtro-periodo-estudios',
                idTrigger: 'btn-trigger-periodo-estudios',
                idLabel: 'lbl-trigger-periodo-estudios',
                idArrow: 'arrow-trigger-periodo-estudios',
                idMenu: 'menu-dropdown-periodo-estudios',
                idInput: 'input-buscar-periodo-estudios',
                idBtnLimpiar: 'btn-limpiar-periodo-estudios',
                idLista: 'lista-opciones-periodo-estudios',
                opciones: opcionesPeriodoEstudios,
                esMultiple: true,
                permitirTodas: true,
                textoTodas: "Todos",
                valorInicial: [],
                onSelect: () => {
                    renderizarMatrizEstudios();
                }
            });

            const regimenes = new Set();
            const estados = new Set();
            const tipos = new Set();

            db_estudios_tarifarios.forEach(item => {
                if (item.regimen) regimenes.add(item.regimen);
                if (item.estado) estados.add(item.estado);
                if (item.tipo) tipos.add(item.tipo);
            });

            const selRegimen = document.getElementById('filtro-regimen-estudios');
            const selEstado = document.getElementById('filtro-estado-estudios');
            const selTipo = document.getElementById('filtro-tipo-estudios');
            if (selRegimen) {
                selRegimen.innerHTML = '<option value="">Todos los regímenes</option>' +
                    Array.from(regimenes).sort().map(reg => `<option value="${reg}">${reg}</option>`).join('');
            }
            if (selEstado) {
                selEstado.innerHTML = '<option value="">Todos los estados</option>' +
                    Array.from(estados).sort().map(e => `<option value="${e}">${e}</option>`).join('');
            }
            if (selTipo) {
                selTipo.innerHTML = '<option value="">Todos los tipos</option>' +
                    Array.from(tipos).sort().map(tp => `<option value="${tp}">${tp}</option>`).join('');
            }
        }

        function aplicarFiltrosEstudios() {
            renderizarMatrizEstudios();
        }

        function limpiarFiltrosEstudios() {
            if (dropdownEpsEstudiosInstance) dropdownEpsEstudiosInstance.limpiar();
            if (dropdownPeriodoEstudiosInstance) dropdownPeriodoEstudiosInstance.limpiar();
            const regimen = document.getElementById('filtro-regimen-estudios');
            const servicio = document.getElementById('filtro-servicio-estudios');
            const estado = document.getElementById('filtro-estado-estudios');
            const tipo = document.getElementById('filtro-tipo-estudios');
            if (regimen) regimen.value = '';
            if (servicio) servicio.value = '';
            if (estado) estado.value = '';
            if (tipo) tipo.value = '';

            renderizarMatrizEstudios();
        }

        const collatorDocs = new Intl.Collator('es', { numeric: true, sensitivity: 'base' });
        let ordenEpsEstudios = 'ascending';
        let ordenEpsRcd = 'ascending';

        function toggleOrdenEpsEstudios() {
            ordenEpsEstudios = ordenEpsEstudios === 'ascending' ? 'descending' : 'ascending';
            const th = document.getElementById('th-estudios-eps');
            if (th) th.setAttribute('aria-sort', ordenEpsEstudios);
            renderizarMatrizEstudios();
            const btn = th ? th.querySelector('.sort-btn') : null;
            if (btn) btn.focus();
        }

        function toggleOrdenEpsRcd() {
            ordenEpsRcd = ordenEpsRcd === 'ascending' ? 'descending' : 'ascending';
            const th = document.getElementById('th-rcd-eps');
            if (th) th.setAttribute('aria-sort', ordenEpsRcd);
            renderizarMatrizRcd();
            const btn = th ? th.querySelector('.sort-btn') : null;
            if (btn) btn.focus();
        }

        function renderizarMatrizEstudios() {
            const tbody = document.getElementById('tabla-cuerpo-estudios');
            if (!tbody) return;

            if (typeof db_estudios_tarifarios === 'undefined' || !db_estudios_tarifarios.length) {
                tbody.innerHTML = '<tr><td colspan="7" class="text-center py-8 text-gray-400 italic">No hay datos de Estudios Tarifarios disponibles.</td></tr>';
                return;
            }

            // Obtener valores de filtros
            const epsSeleccionadas = dropdownEpsEstudiosInstance ? dropdownEpsEstudiosInstance.getValores() : [];
            const codigosSeleccionadosSet = new Set(epsSeleccionadas.map(c => String(c).padStart(3, '0')));

            const filtroRegimen = document.getElementById('filtro-regimen-estudios')?.value || '';
            const filtroServicio = document.getElementById('filtro-servicio-estudios')?.value || '';
            const periodosSeleccionados = dropdownPeriodoEstudiosInstance ? dropdownPeriodoEstudiosInstance.getValores() : [];
            const periodosSet = new Set(periodosSeleccionados);
            const filtroEstado = document.getElementById('filtro-estado-estudios')?.value || '';
            const filtroTipo = document.getElementById('filtro-tipo-estudios')?.value || '';
            const queryRapidaEst = (document.getElementById('busqueda-rapida-estudios')?.value || '').trim().toLowerCase();

            const cumpleEstudio = (e) => {
                if (filtroServicio && normalizarTipoServicioDoc(e.tipo_servicio) !== filtroServicio) return false;
                if (periodosSet.size > 0) {
                    const pBase = normalizarPeriodoBaseDoc(e.periodo);
                    if (!periodosSet.has(pBase) && !periodosSet.has(e.periodo)) return false;
                }
                if (filtroEstado && e.estado !== filtroEstado) return false;
                if (filtroTipo && e.tipo !== filtroTipo) return false;
                return true;
            };

            const haySubfiltroEstudios = Boolean(filtroServicio || periodosSet.size > 0 || filtroEstado || filtroTipo);

            // Mapear todas las 50 EPS
            const epsMap = new Map();
            db_estudios_tarifarios.forEach(item => {
                const cod = String(item.cod_ep || '').padStart(3, '0');
                if (!epsMap.has(cod)) {
                    epsMap.set(cod, {
                        cod_ep: cod,
                        num: parseInt(cod, 10) || 999,
                        ep: item.ep,
                        region: item.region || '',
                        tamano: item.tamano || '',
                        regimen: item.regimen || '',
                        estudios: []
                    });
                }
                epsMap.get(cod).estudios.push(item);
            });

            const todasEps = Array.from(epsMap.values()).sort((a, b) => a.num - b.num);

            // Filtrar EPS
            const epsFiltradas = todasEps.filter(item => {
                // 1. Filtro Empresa Prestadora
                if (codigosSeleccionadosSet.size > 0 && !codigosSeleccionadosSet.has(item.cod_ep)) {
                    return false;
                }

                // 2. Filtro Régimen
                if (filtroRegimen && String(item.regimen || '').toUpperCase() !== filtroRegimen.toUpperCase()) return false;

                // 3..6. Filtros de Servicio, Periodo, Estado y Tipo
                if (haySubfiltroEstudios) {
                    const tieneMatch = item.estudios.some(cumpleEstudio);
                    if (!tieneMatch) return false;
                }

                // 7. Búsqueda rápida por texto libre
                if (queryRapidaEst) {
                    const blobEps = `${item.cod_ep} ${item.ep || ''} ${item.region || ''} ${item.regimen || ''} ` +
                        item.estudios.map(e => `${e.periodo || ''} ${e.quinquenio || ''} ${e.estado || ''} ${e.tipo || ''} ${e.comentario || ''}`).join(' ');
                    if (!blobEps.toLowerCase().includes(queryRapidaEst)) return false;
                }

                return true;
            });

            if (ordenEpsEstudios === 'descending') {
                epsFiltradas.sort((a, b) => collatorDocs.compare(b.ep || '', a.ep || ''));
            } else if (document.getElementById('th-estudios-eps')?.getAttribute('aria-sort') === 'ascending') {
                epsFiltradas.sort((a, b) => collatorDocs.compare(a.ep || '', b.ep || ''));
            }

            // Actualizar KPIs sobre los estudios visibles tras aplicar filtros
            const totalEstudiosVisibles = epsFiltradas.reduce((acc, curr) => acc + curr.estudios.filter(cumpleEstudio).length, 0);
            const vigentesCount = epsFiltradas.reduce((acc, curr) => acc + curr.estudios.filter(e => cumpleEstudio(e) && e.estado === 'Vigente').length, 0);
            const linksCount = epsFiltradas.reduce((acc, curr) => acc + curr.estudios.filter(e => cumpleEstudio(e) && e.link && e.link.trim()).length, 0);

            const kpiEps = document.getElementById('kpi-estudios-eps');
            const kpiTotal = document.getElementById('kpi-estudios-total');
            const kpiVigentes = document.getElementById('kpi-estudios-vigentes');
            const kpiLinks = document.getElementById('kpi-estudios-links');
            const badgeContador = document.getElementById('badge-contador-estudios');
            const kpiSidebarEstudios = document.getElementById('kpi-sidebar-estudios');

            if (kpiEps) kpiEps.textContent = epsFiltradas.length;
            if (kpiTotal) kpiTotal.textContent = totalEstudiosVisibles;
            if (kpiVigentes) kpiVigentes.textContent = vigentesCount;
            if (kpiLinks) kpiLinks.textContent = linksCount;
            if (badgeContador) badgeContador.textContent = `${epsFiltradas.length} de ${todasEps.length} EPS`;
            if (kpiSidebarEstudios) kpiSidebarEstudios.textContent = `Mostrando ${epsFiltradas.length} de ${todasEps.length} EPS`;

            if (epsFiltradas.length === 0) {
                tbody.innerHTML = '<tr><td colspan="7" class="text-center py-8 text-gray-400 italic">No se encontraron Empresas Prestadoras que coincidan con los filtros aplicados.</td></tr>';
                return;
            }

            const columnasPeriodos = ['I PR', 'II PR', 'III PR', 'IV PR', 'V PR'];

            // Construir filas
            let html = '';
            epsFiltradas.forEach((epsItem, idx) => {
                const bgRow = idx % 2 === 0 ? 'bg-white' : 'bg-slate-50/60';
                const bgStickyN = idx % 2 === 0 ? 'bg-white' : 'bg-[#f8fafc]';
                const bgStickyNom = idx % 2 === 0 ? 'bg-white' : 'bg-[#f8fafc]';

                html += `<tr class="${bgRow} hover:bg-blue-50/50 transition-colors border-b border-gray-100">`;

                // Col 0: N° (Sticky)
                html += `<td class="py-3 px-3 text-center text-xs font-bold text-blue-900 border-r border-gray-200 ${bgStickyN}" style="position: sticky; left: 0; z-index: 10;">
                    <span class="inline-block px-1.5 py-0.5 rounded bg-blue-100/70 text-blue-900 font-mono text-[11px] shadow-sm">${epsItem.cod_ep}</span>
                </td>`;

                // Col 1: EPS (Sticky)
                const tagTamano = epsItem.tamano ? `<span class="px-1.5 py-0.5 rounded text-[9.5px] font-semibold bg-gray-100 text-gray-600 border border-gray-200">${epsItem.tamano}</span>` : '';
                const tagRegimen = epsItem.regimen ? `<span class="px-1.5 py-0.5 rounded text-[9.5px] font-semibold ${epsItem.regimen === 'RAT' ? 'bg-amber-100 text-amber-800 border border-amber-200' : 'bg-blue-100 text-blue-800 border border-blue-200'}">${epsItem.regimen}</span>` : '';
                const tagRegion = epsItem.region ? `<span class="text-[10.5px] text-gray-500 font-medium">📍 ${epsItem.region}</span>` : '';

                html += `<td class="py-3 px-3.5 text-left border-r border-gray-200 ${bgStickyNom}" style="position: sticky; left: 48px; z-index: 10; min-width: 260px; max-width: 320px;">
                    <div class="font-bold text-xs text-gray-900 leading-tight">${epsItem.ep}</div>
                    <div class="flex items-center gap-1.5 mt-1 flex-wrap">
                        ${tagRegion}
                        ${tagTamano}
                        ${tagRegimen}
                    </div>
                </td>`;

                // Columnas I PR a V PR
                columnasPeriodos.forEach(colPR => {
                    let matchEstudios = epsItem.estudios.filter(e => normalizarPeriodoBaseDoc(e.periodo) === colPR && cumpleEstudio(e));

                    if (matchEstudios.length === 0) {
                        html += `<td class="py-3 px-2 text-center text-gray-300 text-xs border-r border-gray-100">-</td>`;
                    } else {
                        html += `<td class="py-2 px-2 text-center border-r border-gray-100 align-middle">
                            <div class="flex flex-col items-center justify-center gap-1.5">`;

                        matchEstudios.forEach(est => {
                            const isVigente = est.estado === 'Vigente';
                            const isModif = (est.periodo && est.periodo.includes('- C')) || (est.tipo && est.tipo.toLowerCase().includes('modificad'));
                            const isSubterr = normalizarTipoServicioDoc(est.tipo_servicio) === 'Aguas Subterráneas';
                            const quinquenioTexto = est.quinquenio || 'Ver Estudio';

                            const tooltip = `Empresa: ${epsItem.ep}\nServicio: ${normalizarTipoServicioDoc(est.tipo_servicio)}\nPeriodo: ${est.periodo}\nQuinquenio: ${est.quinquenio || 'S/D'}\nTipo: ${est.tipo || 'S/D'}\nEstado: ${est.estado || 'S/D'}\nFecha Aprobación: ${est.fecha_aprobacion || 'S/F'}`;

                            if (est.link && est.link.trim() !== '') {
                                const badgeColorClass = isVigente
                                    ? 'bg-blue-50 text-blue-800 border-blue-300 hover:bg-blue-100 hover:border-blue-500 shadow-sm'
                                    : 'bg-slate-50 text-slate-700 border-slate-200 hover:bg-blue-50 hover:text-blue-800 hover:border-blue-300';

                                html += `<a href="${est.link}" target="_blank" rel="noopener noreferrer"
                                    title="${tooltip.replace(/"/g, '&quot;')}"
                                    class="inline-flex items-center gap-1 px-2.5 py-1.5 rounded-lg text-xs font-bold border transition-all transform hover:-translate-y-0.5 cursor-pointer ${badgeColorClass}">
                                    <svg class="w-3.5 h-3.5 text-blue-600 flex-shrink-0" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M9 12h6m-6 4h6m2 5H7a2 2 0 01-2-2V5a2 2 0 012-2h5.586a1 1 0 01.707.293l5.414 5.414a1 1 0 01.293.707V19a2 2 0 01-2 2z"/></svg>
                                    <span>${quinquenioTexto}</span>
                                    ${isModif ? '<span class="text-[9px] font-extrabold bg-amber-100 text-amber-800 px-1 py-0.2 rounded border border-amber-300">Modif</span>' : ''}
                                    ${isSubterr ? '<span class="text-[9px] font-extrabold bg-cyan-100 text-cyan-800 px-1 py-0.2 rounded border border-cyan-300">Subterr.</span>' : ''}
                                    <svg class="w-3 h-3 text-blue-400 opacity-80 ml-0.5" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M10 6H6a2 2 0 00-2 2v10a2 2 0 002 2h10a2 2 0 002-2v-4M14 4h6m0 0v6m0-6L10 14"/></svg>
                                </a>`;
                            } else {
                                html += `<span title="${tooltip.replace(/"/g, '&quot;')}" class="inline-flex items-center gap-1 px-2 py-1 rounded text-xs font-semibold bg-gray-100 text-gray-600 border border-gray-200">
                                    <span>${quinquenioTexto}</span>
                                    ${isModif ? '<span class="text-[9px] font-bold bg-amber-100 text-amber-800 px-1 rounded">Modif</span>' : ''}
                                    ${isSubterr ? '<span class="text-[9px] font-bold bg-cyan-100 text-cyan-800 px-1 rounded">Subterr.</span>' : ''}
                                </span>`;
                            }
                        });

                        html += `</div></td>`;
                    }
                });

                html += `</tr>`;
            });

            tbody.innerHTML = html;
        }


        function exportarEstudiosExcel() {
            if (typeof XLSX === 'undefined') {
                mostrarToast('La librería SheetJS (XLSX) no está cargada.', 'error');
                return;
            }

            if (typeof db_estudios_tarifarios === 'undefined' || !db_estudios_tarifarios.length) {
                mostrarToast('No hay datos para exportar.', 'warning');
                return;
            }

            const epsSeleccionadas = dropdownEpsEstudiosInstance ? dropdownEpsEstudiosInstance.getValores() : [];
            const codigosSeleccionadosSet = new Set(epsSeleccionadas.map(c => String(c).padStart(3, '0')));
            const filtroRegimen = document.getElementById('filtro-regimen-estudios')?.value || '';
            const filtroServicio = document.getElementById('filtro-servicio-estudios')?.value || '';
            const periodosSeleccionados = dropdownPeriodoEstudiosInstance ? dropdownPeriodoEstudiosInstance.getValores() : [];
            const periodosSet = new Set(periodosSeleccionados);
            const filtroEstado = document.getElementById('filtro-estado-estudios')?.value || '';
            const filtroTipo = document.getElementById('filtro-tipo-estudios')?.value || '';

            const cumpleEstudio = (e) => {
                if (filtroServicio && normalizarTipoServicioDoc(e.tipo_servicio) !== filtroServicio) return false;
                if (periodosSet.size > 0) {
                    const pBase = normalizarPeriodoBaseDoc(e.periodo);
                    if (!periodosSet.has(pBase) && !periodosSet.has(e.periodo)) return false;
                }
                if (filtroEstado && e.estado !== filtroEstado) return false;
                if (filtroTipo && e.tipo !== filtroTipo) return false;
                return true;
            };
            const haySubfiltroEstudios = Boolean(filtroServicio || periodosSet.size > 0 || filtroEstado || filtroTipo);

            // Mapear todas las 50 EPS
            const epsMap = new Map();
            db_estudios_tarifarios.forEach(item => {
                const cod = String(item.cod_ep || '').padStart(3, '0');
                if (!epsMap.has(cod)) {
                    epsMap.set(cod, {
                        cod_ep: cod,
                        num: parseInt(cod, 10) || 999,
                        ep: item.ep,
                        region: item.region || '',
                        tamano: item.tamano || '',
                        regimen: item.regimen || '',
                        estudios: []
                    });
                }
                epsMap.get(cod).estudios.push(item);
            });

            const todasEps = Array.from(epsMap.values()).sort((a, b) => a.num - b.num).filter(item => {
                if (codigosSeleccionadosSet.size > 0 && !codigosSeleccionadosSet.has(item.cod_ep)) return false;
                if (filtroRegimen && String(item.regimen || '').toUpperCase() !== filtroRegimen.toUpperCase()) return false;
                if (haySubfiltroEstudios && !item.estudios.some(cumpleEstudio)) return false;
                return true;
            });

            const filasExcel = [
                ['Cod. EPS', 'Empresa Prestadora', 'Región', 'Tamaño', 'Régimen', 'I PR', 'II PR', 'III PR', 'IV PR', 'V PR']
            ];

            todasEps.forEach(epsItem => {
                const getPeriodText = (colPR) => {
                    const matches = epsItem.estudios.filter(e => normalizarPeriodoBaseDoc(e.periodo) === colPR && cumpleEstudio(e));
                    if (!matches.length) return '-';
                    return matches.map(m => m.quinquenio || m.periodo).join(' | ');
                };

                filasExcel.push([
                    epsItem.cod_ep,
                    epsItem.ep,
                    epsItem.region,
                    epsItem.tamano,
                    epsItem.regimen,
                    getPeriodText('I PR'),
                    getPeriodText('II PR'),
                    getPeriodText('III PR'),
                    getPeriodText('IV PR'),
                    getPeriodText('V PR')
                ]);
            });

            const ws = XLSX.utils.aoa_to_sheet(filasExcel);
            const wb = XLSX.utils.book_new();
            XLSX.utils.book_append_sheet(wb, ws, 'Estudios Tarifarios');
            XLSX.writeFile(wb, 'SUNASS_Matriz_Estudios_Tarifarios.xlsx');
            if (typeof mostrarToast === 'function') mostrarToast('Matriz de Estudios Tarifarios exportada a Excel.', 'success');
        }


        // =========================================================================
        // MÓDULO 2: RESOLUCIONES DE CONSEJO DIRECTIVO (RCD) (CONTROLADOR Y MATRIZ)
        // =========================================================================

        function inicializarFiltrosRcd() {
            if (typeof db_resoluciones_cd === 'undefined' || !db_resoluciones_cd.length) return;

            // 1. Inicializar Dropdown PowerBI de Empresas Prestadoras (RCD)
            const epsMapRcd = new Map();
            db_resoluciones_cd.forEach(item => {
                const cod = String(item.cod_ep || '').padStart(3, '0');
                if (!epsMapRcd.has(cod)) {
                    epsMapRcd.set(cod, {
                        value: cod,
                        label: `${cod}. ${item.ep}`,
                        searchText: `${cod} ${item.ep}`
                    });
                }
            });
            const opcionesRcdEps = Array.from(epsMapRcd.values()).sort((a, b) => parseInt(a.value, 10) - parseInt(b.value, 10));

            dropdownEpsRcdInstance = crearDropdownPowerBI({
                idContenedor: 'contenedor-filtro-eps-rcd',
                idTrigger: 'btn-trigger-eps-rcd',
                idLabel: 'lbl-trigger-eps-rcd',
                idArrow: 'arrow-trigger-eps-rcd',
                idMenu: 'menu-dropdown-eps-rcd',
                idInput: 'input-buscar-eps-rcd',
                idBtnLimpiar: 'btn-limpiar-eps-rcd',
                idLista: 'lista-opciones-eps-rcd',
                opciones: opcionesRcdEps,
                esMultiple: true,
                permitirTodas: true,
                textoTodas: "Todas",
                valorInicial: [],
                onSelect: () => {
                    renderizarMatrizRcd();
                }
            });

            // 4. Inicializar Dropdown PowerBI de Periodo Regulatorio (RCD)
            const ordenRomanosRcd = ['I PR', 'II PR', 'III PR', 'IV PR', 'V PR'];
            const periodosSetRcd = new Set();
            db_resoluciones_cd.forEach(item => {
                const pBase = normalizarPeriodoBaseDoc(item.periodo);
                if (pBase) periodosSetRcd.add(pBase);
            });
            const opcionesPeriodoRcd = ordenRomanosRcd
                .filter(p => periodosSetRcd.has(p) || p === 'V PR')
                .map(p => ({ value: p, label: p, searchText: p }));

            dropdownPeriodoRcdInstance = crearDropdownPowerBI({
                idContenedor: 'contenedor-filtro-periodo-rcd',
                idTrigger: 'btn-trigger-periodo-rcd',
                idLabel: 'lbl-trigger-periodo-rcd',
                idArrow: 'arrow-trigger-periodo-rcd',
                idMenu: 'menu-dropdown-periodo-rcd',
                idInput: 'input-buscar-periodo-rcd',
                idBtnLimpiar: 'btn-limpiar-periodo-rcd',
                idLista: 'lista-opciones-periodo-rcd',
                opciones: opcionesPeriodoRcd,
                esMultiple: true,
                permitirTodas: true,
                textoTodas: "Todos",
                valorInicial: [],
                onSelect: () => {
                    renderizarMatrizRcd();
                }
            });

            const regiones = new Set();
            const tamanos = new Set();
            const regimenes = new Set();
            const estados = new Set();
            const tipos = new Set();

            db_resoluciones_cd.forEach(item => {
                if (item.region) regiones.add(item.region);
                if (item.tamano) tamanos.add(item.tamano);
                if (item.regimen) regimenes.add(item.regimen);
                if (item.estado) estados.add(item.estado);
                if (item.tipo) tipos.add(item.tipo);
            });

            // 5. Inicializar Dropdown PowerBI de Tipo de RCD (Selección múltiple)
            const opcionesTipoRcd = [
                { value: 'Definitiva', label: 'Definitiva', searchText: 'definitiva' },
                { value: 'Definitiva modificada', label: 'Definitiva modificada', searchText: 'definitiva modificada' },
                { value: 'Proyecto', label: 'Proyecto', searchText: 'proyecto tarifario' },
                { value: 'Proyecto de modificatoria', label: 'Proyecto de modificatoria', searchText: 'proyecto de modificatoria' }
            ];

            dropdownTipoRcdInstance = crearDropdownPowerBI({
                idContenedor: 'contenedor-filtro-tipo-rcd',
                idTrigger: 'btn-trigger-tipo-rcd',
                idLabel: 'lbl-trigger-tipo-rcd',
                idArrow: 'arrow-trigger-tipo-rcd',
                idMenu: 'menu-dropdown-tipo-rcd',
                idInput: 'input-buscar-tipo-rcd',
                idBtnLimpiar: 'btn-limpiar-tipo-rcd',
                idLista: 'lista-opciones-tipo-rcd',
                opciones: opcionesTipoRcd,
                esMultiple: true,
                permitirTodas: true,
                textoTodas: "Todas las resoluciones",
                valorInicial: ['Definitiva', 'Definitiva modificada'],
                onSelect: () => {
                    renderizarMatrizRcd();
                }
            });

            const selRegimen = document.getElementById('filtro-regimen-rcd');
            const selEstado = document.getElementById('filtro-estado-rcd');
            if (selRegimen) {
                selRegimen.innerHTML = '<option value="">Todos los regímenes</option>' +
                    Array.from(regimenes).sort().map(reg => `<option value="${reg}">${reg}</option>`).join('');
            }
            if (selEstado) {
                selEstado.innerHTML = '<option value="">Todos los estados</option>' +
                    Array.from(estados).sort().map(e => `<option value="${e}">${e}</option>`).join('');
            }
        }

        function aplicarFiltrosRcd() {
            renderizarMatrizRcd();
        }

        function limpiarFiltrosRcd() {
            if (dropdownEpsRcdInstance) dropdownEpsRcdInstance.limpiar();
            if (dropdownPeriodoRcdInstance) dropdownPeriodoRcdInstance.limpiar();
            if (dropdownTipoRcdInstance) dropdownTipoRcdInstance.setValor(['Definitiva', 'Definitiva modificada']);
            const regimen = document.getElementById('filtro-regimen-rcd');
            const servicio = document.getElementById('filtro-servicio-rcd');
            const estado = document.getElementById('filtro-estado-rcd');
            if (regimen) regimen.value = '';
            if (servicio) servicio.value = '';
            if (estado) estado.value = '';

            renderizarMatrizRcd();
        }

        function renderizarMatrizRcd() {
            const tbody = document.getElementById('tabla-cuerpo-rcd');
            if (!tbody) return;

            if (typeof db_resoluciones_cd === 'undefined' || !db_resoluciones_cd.length) {
                tbody.innerHTML = '<tr><td colspan="7" class="text-center py-8 text-gray-400 italic">No hay datos de Resoluciones de Consejo Directivo (RCD) disponibles.</td></tr>';
                return;
            }

            // Obtener valores de filtros
            const epsSeleccionadas = dropdownEpsRcdInstance ? dropdownEpsRcdInstance.getValores() : [];
            const codigosSeleccionadosSet = new Set(epsSeleccionadas.map(c => String(c).padStart(3, '0')));

            const filtroRegimen = document.getElementById('filtro-regimen-rcd')?.value || '';
            const filtroServicio = document.getElementById('filtro-servicio-rcd')?.value || '';
            const periodosSeleccionados = dropdownPeriodoRcdInstance ? dropdownPeriodoRcdInstance.getValores() : [];
            const periodosSet = new Set(periodosSeleccionados);
            const tiposSeleccionados = dropdownTipoRcdInstance ? dropdownTipoRcdInstance.getValores() : ['Definitiva', 'Definitiva modificada'];
            const tiposSeleccionadosSet = new Set(tiposSeleccionados);
            const filtroEstado = document.getElementById('filtro-estado-rcd')?.value || '';
            const queryRapidaRcd = (document.getElementById('busqueda-rapida-rcd')?.value || '').trim().toLowerCase();

            const cumpleRcd = (r, ignorarTipo = false) => {
                if (filtroServicio && normalizarTipoServicioDoc(r.tipo_servicio) !== filtroServicio) return false;
                if (periodosSet.size > 0) {
                    const pBase = normalizarPeriodoBaseDoc(r.periodo);
                    if (!periodosSet.has(pBase) && !periodosSet.has(r.periodo)) return false;
                }
                if (filtroEstado && r.estado !== filtroEstado) return false;
                if (!ignorarTipo && tiposSeleccionadosSet.size > 0 && !tiposSeleccionadosSet.has(r.tipo)) return false;
                return true;
            };

            const haySubfiltroRcd = Boolean(filtroServicio || periodosSet.size > 0 || filtroEstado || tiposSeleccionadosSet.size > 0);

            // Mapear todas las 50 EPS
            const epsMap = new Map();
            db_resoluciones_cd.forEach(item => {
                const cod = String(item.cod_ep || '').padStart(3, '0');
                if (!epsMap.has(cod)) {
                    epsMap.set(cod, {
                        cod_ep: cod,
                        num: parseInt(cod, 10) || 999,
                        ep: item.ep,
                        region: item.region || '',
                        tamano: item.tamano || '',
                        regimen: item.regimen || '',
                        resoluciones: []
                    });
                }
                epsMap.get(cod).resoluciones.push(item);
            });

            const todasEps = Array.from(epsMap.values()).sort((a, b) => a.num - b.num);

            // Filtrar EPS
            const epsFiltradas = todasEps.filter(item => {
                if (codigosSeleccionadosSet.size > 0 && !codigosSeleccionadosSet.has(item.cod_ep)) {
                    return false;
                }

                if (filtroRegimen && String(item.regimen || '').toUpperCase() !== filtroRegimen.toUpperCase()) return false;

                if (haySubfiltroRcd) {
                    const tieneMatch = item.resoluciones.some(r => cumpleRcd(r, false));
                    if (!tieneMatch) return false;
                }

                if (queryRapidaRcd) {
                    const blobRcd = `${item.cod_ep} ${item.ep || ''} ${item.region || ''} ${item.regimen || ''} ` +
                        item.resoluciones.map(r => `${r.rcd_num || ''} ${r.titulo || ''} ${r.quinquenio || ''} ${r.periodo || ''} ${r.comentario || ''}`).join(' ');
                    if (!blobRcd.toLowerCase().includes(queryRapidaRcd)) return false;
                }

                return true;
            });

            if (ordenEpsRcd === 'descending') {
                epsFiltradas.sort((a, b) => collatorDocs.compare(b.ep || '', a.ep || ''));
            } else if (document.getElementById('th-rcd-eps')?.getAttribute('aria-sort') === 'ascending') {
                epsFiltradas.sort((a, b) => collatorDocs.compare(a.ep || '', b.ep || ''));
            }

            // Contar métricas
            let totalDefinitivas = 0;
            let totalVigentes = 0;
            let totalProyectos = 0;
            let totalVisibles = 0;

            epsFiltradas.forEach(eps => {
                eps.resoluciones.forEach(r => {
                    if (!cumpleRcd(r, true)) return;
                    if (r.tipo === 'Definitiva') totalDefinitivas++;
                    if (r.estado === 'Vigente') totalVigentes++;
                    if (r.tipo && r.tipo.toLowerCase().includes('proyecto')) totalProyectos++;
                    
                    if (tiposSeleccionadosSet.size === 0 || tiposSeleccionadosSet.has(r.tipo)) {
                        totalVisibles++;
                    }
                });
            });

            const kpiDef = document.getElementById('kpi-rcd-definitivas');
            const kpiVig = document.getElementById('kpi-rcd-vigentes');
            const kpiProy = document.getElementById('kpi-rcd-proyectos');
            const kpiTot = document.getElementById('kpi-rcd-total');
            const badgeCont = document.getElementById('badge-contador-rcd');
            const badgeTipo = document.getElementById('badge-tipo-rcd');
            const kpiSidebarRcd = document.getElementById('kpi-sidebar-rcd');

            if (kpiDef) kpiDef.textContent = totalDefinitivas;
            if (kpiVig) kpiVig.textContent = totalVigentes;
            if (kpiProy) kpiProy.textContent = totalProyectos;
            if (kpiTot) kpiTot.textContent = totalVisibles;
            if (badgeCont) badgeCont.textContent = `${epsFiltradas.length} de ${todasEps.length} EPS`;
            if (kpiSidebarRcd) kpiSidebarRcd.textContent = `Mostrando ${epsFiltradas.length} de ${todasEps.length} EPS`;
            if (badgeTipo) {
                if (tiposSeleccionadosSet.size === 0) {
                    badgeTipo.textContent = 'Todas las resoluciones';
                } else if (tiposSeleccionadosSet.size === 1) {
                    badgeTipo.textContent = `Filtro: ${Array.from(tiposSeleccionadosSet)[0]}`;
                } else {
                    badgeTipo.textContent = `Filtro: ${tiposSeleccionadosSet.size} tipos seleccionados`;
                }
            }

            if (epsFiltradas.length === 0) {
                tbody.innerHTML = '<tr><td colspan="7" class="text-center py-8 text-gray-400 italic">No se encontraron Resoluciones que coincidan con los filtros aplicados.</td></tr>';
                return;
            }

            const columnasPeriodos = ['I PR', 'II PR', 'III PR', 'IV PR', 'V PR'];

            let html = '';
            epsFiltradas.forEach((epsItem, idx) => {
                const bgRow = idx % 2 === 0 ? 'bg-white' : 'bg-slate-50/60';
                const bgStickyN = idx % 2 === 0 ? 'bg-white' : 'bg-[#f8fafc]';
                const bgStickyNom = idx % 2 === 0 ? 'bg-white' : 'bg-[#f8fafc]';

                html += `<tr class="${bgRow} hover:bg-indigo-50/40 transition-colors border-b border-gray-100">`;

                // Col 0: N° (Sticky)
                html += `<td class="py-3 px-3 text-center text-xs font-bold text-indigo-900 border-r border-gray-200 ${bgStickyN}" style="position: sticky; left: 0; z-index: 10;">
                    <span class="inline-block px-1.5 py-0.5 rounded bg-indigo-100/70 text-indigo-900 font-mono text-[11px] shadow-sm">${epsItem.cod_ep}</span>
                </td>`;

                // Col 1: EPS (Sticky)
                const tagTamano = epsItem.tamano ? `<span class="px-1.5 py-0.5 rounded text-[9.5px] font-semibold bg-gray-100 text-gray-600 border border-gray-200">${epsItem.tamano}</span>` : '';
                const tagRegimen = epsItem.regimen ? `<span class="px-1.5 py-0.5 rounded text-[9.5px] font-semibold ${epsItem.regimen === 'RAT' ? 'bg-amber-100 text-amber-800 border border-amber-200' : 'bg-indigo-100 text-indigo-800 border border-indigo-200'}">${epsItem.regimen}</span>` : '';
                const tagRegion = epsItem.region ? `<span class="text-[10.5px] text-gray-500 font-medium">📍 ${epsItem.region}</span>` : '';

                html += `<td class="py-3 px-3.5 text-left border-r border-gray-200 ${bgStickyNom}" style="position: sticky; left: 48px; z-index: 10; min-width: 260px; max-width: 320px;">
                    <div class="font-bold text-xs text-gray-900 leading-tight">${epsItem.ep}</div>
                    <div class="flex items-center gap-1.5 mt-1 flex-wrap">
                        ${tagRegion}
                        ${tagTamano}
                        ${tagRegimen}
                    </div>
                </td>`;

                // Columnas I PR a V PR
                columnasPeriodos.forEach(colPR => {
                    let matchRcd = epsItem.resoluciones.filter(r => normalizarPeriodoBaseDoc(r.periodo) === colPR && cumpleRcd(r, false));

                    if (matchRcd.length === 0) {
                        html += `<td class="py-3 px-2 text-center text-gray-300 text-xs border-r border-gray-100">-</td>`;
                    } else {
                        html += `<td class="py-2 px-2 text-center border-r border-gray-100 align-middle">
                            <div class="flex flex-col items-center justify-center gap-1.5">`;

                        matchRcd.forEach(rcdItem => {
                            const isSubterr = normalizarTipoServicioDoc(rcdItem.tipo_servicio) === 'Aguas Subterráneas';
                            const tooltip = `Empresa: ${epsItem.ep}\nServicio: ${normalizarTipoServicioDoc(rcdItem.tipo_servicio)}\nPeriodo: ${rcdItem.periodo}\nResolución: RCD N° ${rcdItem.rcd_num || 'S/N'}\nTipo: ${rcdItem.tipo}\nEstado: ${rcdItem.estado || 'S/D'}\nQuinquenio: ${rcdItem.quinquenio || 'S/D'}\nPublicado: ${rcdItem.fecha_publicacion || 'S/F'}`;

                            let badgeStyle = 'bg-emerald-50 text-emerald-800 border-emerald-300 hover:bg-emerald-100 hover:border-emerald-500';
                            let tipoTag = '';

                            if (rcdItem.tipo === 'Definitiva') {
                                badgeStyle = 'bg-emerald-50 text-emerald-800 border-emerald-300 hover:bg-emerald-100 hover:border-emerald-500 shadow-sm';
                            } else if (rcdItem.tipo === 'Definitiva modificada') {
                                badgeStyle = 'bg-purple-50 text-purple-800 border-purple-300 hover:bg-purple-100 hover:border-purple-500 shadow-sm';
                                tipoTag = '<span class="text-[9px] font-extrabold bg-purple-200/80 text-purple-900 px-1 py-0.2 rounded">Modif</span>';
                            } else if (rcdItem.tipo === 'Proyecto') {
                                badgeStyle = 'bg-amber-50 text-amber-800 border-amber-300 hover:bg-amber-100 hover:border-amber-500 shadow-sm';
                                tipoTag = '<span class="text-[9px] font-extrabold bg-amber-200/80 text-amber-900 px-1 py-0.2 rounded">Proy</span>';
                            } else if (rcdItem.tipo === 'Proyecto de modificatoria') {
                                badgeStyle = 'bg-slate-50 text-slate-800 border-slate-300 hover:bg-slate-100 hover:border-slate-500 shadow-sm';
                                tipoTag = '<span class="text-[9px] font-extrabold bg-slate-200 text-slate-800 px-1 py-0.2 rounded">Proy Mod</span>';
                            }

                            const subTag = isSubterr ? '<span class="text-[9px] font-extrabold bg-cyan-100 text-cyan-800 px-1 py-0.2 rounded border border-cyan-300">Subterr.</span>' : '';
                            const rcdLabel = rcdItem.rcd_num ? `RCD ${rcdItem.rcd_num}` : 'Resolución';
                            const quinquenioSub = rcdItem.quinquenio ? `<span class="text-[9.5px] opacity-75 font-normal">(${rcdItem.quinquenio})</span>` : '';

                            if (rcdItem.link && rcdItem.link.trim() !== '') {
                                html += `<a href="${rcdItem.link}" target="_blank" rel="noopener noreferrer"
                                    title="${tooltip.replace(/"/g, '&quot;')}"
                                    class="inline-flex flex-col items-center justify-center px-2 py-1 rounded-lg text-xs font-bold border transition-all transform hover:-translate-y-0.5 cursor-pointer ${badgeStyle}">
                                    <div class="flex items-center gap-1">
                                        <svg class="w-3 h-3 flex-shrink-0 opacity-80" fill="currentColor" viewBox="0 0 20 20"><path fill-rule="evenodd" d="M10 2a1 1 0 011 1v1.323l3.954 1.582 1.599-.8a1 1 0 01.894 1.79l-1.233.616 1.738 5.42a1 1 0 01-.285 1.05A3.989 3.989 0 0115 15a3.989 3.989 0 01-2.667-1.019 1 1 0 01-.285-1.05l1.715-5.349L11 6.477V16h2a1 1 0 110 2H7a1 1 0 110-2h2V6.477L6.237 7.582l1.715 5.349a1 1 0 01-.285 1.05A3.989 3.989 0 015 15a3.989 3.989 0 01-2.667-1.019 1 1 0 01-.285-1.05l1.738-5.42-1.233-.617a1 1 0 01.894-1.788l1.599.799L9 4.323V3a1 1 0 011-1z" clip-rule="evenodd"/></svg>
                                        <span>${rcdLabel}</span>
                                        ${tipoTag}
                                        ${subTag}
                                        <svg class="w-2.5 h-2.5 opacity-60 ml-0.5" fill="none" stroke="currentColor" viewBox="0 0 24 24"><path stroke-linecap="round" stroke-linejoin="round" stroke-width="2" d="M10 6H6a2 2 0 00-2 2v10a2 2 0 002 2h10a2 2 0 002-2v-4M14 4h6m0 0v6m0-6L10 14"/></svg>
                                    </div>
                                    ${quinquenioSub}
                                </a>`;
                            } else {
                                html += `<div title="${tooltip.replace(/"/g, '&quot;')}" class="inline-flex flex-col items-center justify-center px-2 py-1 rounded-lg text-xs font-semibold border ${badgeStyle}">
                                    <div class="flex items-center gap-1">
                                        <span>${rcdLabel}</span>
                                        ${tipoTag}
                                        ${subTag}
                                    </div>
                                    ${quinquenioSub}
                                </div>`;
                            }
                        });

                        html += `</div></td>`;
                    }
                });

                html += `</tr>`;
            });

            tbody.innerHTML = html;
        }

        function exportarRcdExcel() {
            if (typeof XLSX === 'undefined') {
                mostrarToast('La librería SheetJS (XLSX) no está cargada.', 'error');
                return;
            }

            if (typeof db_resoluciones_cd === 'undefined' || !db_resoluciones_cd.length) {
                mostrarToast('No hay datos para exportar.', 'warning');
                return;
            }

            const epsSeleccionadas = dropdownEpsRcdInstance ? dropdownEpsRcdInstance.getValores() : [];
            const codigosSeleccionadosSet = new Set(epsSeleccionadas.map(c => String(c).padStart(3, '0')));
            const filtroRegimen = document.getElementById('filtro-regimen-rcd')?.value || '';
            const filtroServicio = document.getElementById('filtro-servicio-rcd')?.value || '';
            const periodosSeleccionados = dropdownPeriodoRcdInstance ? dropdownPeriodoRcdInstance.getValores() : [];
            const periodosSet = new Set(periodosSeleccionados);
            const tiposSeleccionados = dropdownTipoRcdInstance ? dropdownTipoRcdInstance.getValores() : [];
            const tiposSeleccionadosSet = new Set(tiposSeleccionados);
            const filtroEstado = document.getElementById('filtro-estado-rcd')?.value || '';
            const queryRapidaRcd = (document.getElementById('busqueda-rapida-rcd')?.value || '').trim().toLowerCase();

            const cumpleRcd = (r) => {
                if (filtroServicio && normalizarTipoServicioDoc(r.tipo_servicio) !== filtroServicio) return false;
                if (periodosSet.size > 0) {
                    const pBase = normalizarPeriodoBaseDoc(r.periodo);
                    if (!periodosSet.has(pBase) && !periodosSet.has(r.periodo)) return false;
                }
                if (filtroEstado && r.estado !== filtroEstado) return false;
                if (tiposSeleccionadosSet.size > 0 && !tiposSeleccionadosSet.has(r.tipo)) return false;
                return true;
            };
            const haySubfiltroRcd = Boolean(filtroServicio || periodosSet.size > 0 || filtroEstado || tiposSeleccionadosSet.size > 0);

            const epsMap = new Map();
            db_resoluciones_cd.forEach(item => {
                const cod = String(item.cod_ep || '').padStart(3, '0');
                if (!epsMap.has(cod)) {
                    epsMap.set(cod, {
                        cod_ep: cod,
                        num: parseInt(cod, 10) || 999,
                        ep: item.ep,
                        region: item.region || '',
                        tamano: item.tamano || '',
                        regimen: item.regimen || '',
                        resoluciones: []
                    });
                }
                epsMap.get(cod).resoluciones.push(item);
            });

            const todasEps = Array.from(epsMap.values()).sort((a, b) => a.num - b.num).filter(item => {
                if (codigosSeleccionadosSet.size > 0 && !codigosSeleccionadosSet.has(item.cod_ep)) return false;
                if (filtroRegimen && String(item.regimen || '').toUpperCase() !== filtroRegimen.toUpperCase()) return false;
                if (haySubfiltroRcd && !item.resoluciones.some(cumpleRcd)) return false;
                return true;
            });

            const filasExcel = [
                ['Cod. EPS', 'Empresa Prestadora', 'Región', 'Tamaño', 'Régimen', 'I PR', 'II PR', 'III PR', 'IV PR', 'V PR']
            ];

            todasEps.forEach(epsItem => {
                const getPeriodText = (colPR) => {
                    let matches = epsItem.resoluciones.filter(r => normalizarPeriodoBaseDoc(r.periodo) === colPR && cumpleRcd(r));
                    if (!matches.length) return '-';
                    return matches.map(m => `RCD ${m.rcd_num} (${m.tipo}) [${m.quinquenio}]`).join(' | ');
                };

                filasExcel.push([
                    epsItem.cod_ep,
                    epsItem.ep,
                    epsItem.region,
                    epsItem.tamano,
                    epsItem.regimen,
                    getPeriodText('I PR'),
                    getPeriodText('II PR'),
                    getPeriodText('III PR'),
                    getPeriodText('IV PR'),
                    getPeriodText('V PR')
                ]);
            });

            const ws = XLSX.utils.aoa_to_sheet(filasExcel);
            const wb = XLSX.utils.book_new();
            XLSX.utils.book_append_sheet(wb, ws, 'Resoluciones RCD');
            XLSX.writeFile(wb, 'SUNASS_Matriz_Resoluciones_RCD.xlsx');
            if (typeof mostrarToast === 'function') mostrarToast('Matriz de Resoluciones RCD exportada a Excel.', 'success');
        }



        function actualizarPeriodosMatriz() {
            if (!dropdownPeriodoMatrizInstance) return;

            let codsEps = [];
            if (dropdownEpsMatrizInstance) {
                const vals = dropdownEpsMatrizInstance.getValores();
                codsEps = vals.map(e => normalizarCodigoEps(e));
            }

            const regimenFiltro = document.getElementById('filtro-regimen-matriz') ? document.getElementById('filtro-regimen-matriz').value : '';
            const servicioFiltro = document.getElementById('filtro-servicio-matriz') ? document.getElementById('filtro-servicio-matriz').value : '';

            const codsSet = new Set(codsEps);
            const informesFiltrados = (db_informes || []).filter(item => {
                const cod = normalizarCodigoEps(item.Cod_EP);
                if (codsSet.size > 0 && !codsSet.has(cod)) return false;
                if (regimenFiltro && obtenerRegimenEps(cod) !== regimenFiltro) return false;
                if (servicioFiltro && normalizarTipoServicioDoc(item.Tipo_Servicio) !== normalizarTipoServicioDoc(servicioFiltro)) return false;
                return true;
            });

            const ordenRomanosCreciente = ['I PR', 'II PR', 'III PR', 'IV PR', 'V PR', 'VI PR', 'VII PR', 'VIII PR', 'IX PR', 'X PR'];
            const periodosInformes = [...new Set(
                (informesFiltrados || []).map(item => item.Periodo_Regulatorio).filter(Boolean)
            )].sort((a, b) => {
                const idxA = ordenRomanosCreciente.indexOf(a);
                const idxB = ordenRomanosCreciente.indexOf(b);
                return (idxA !== -1 ? idxA : 99) - (idxB !== -1 ? idxB : 99);
            });

            const opcionesPeriodoMatriz = periodosInformes.map(p => ({
                value: p,
                label: p,
                searchText: p
            }));

            const periodosPrevios = dropdownPeriodoMatrizInstance.getValores();
            const periodosValidos = periodosPrevios.filter(p => periodosInformes.includes(p));
            dropdownPeriodoMatrizInstance.actualizarOpciones(opcionesPeriodoMatriz, periodosValidos);
        }

        function limpiarFiltrosMatriz() {
            if (dropdownEpsMatrizInstance) dropdownEpsMatrizInstance.limpiar();
            const elRegimen = document.getElementById('filtro-regimen-matriz');
            const elServicio = document.getElementById('filtro-servicio-matriz');
            if (elRegimen) elRegimen.value = '';
            if (elServicio) elServicio.value = '';
            if (dropdownPeriodoMatrizInstance) dropdownPeriodoMatrizInstance.limpiar();
            actualizarPeriodosMatriz();
            renderizarMatrizInformes();
        }


        // ========================================================
        // UTILIDADES Y CONTEO DE DOCUMENTOS DE LA MATRIZ (4 TARJETAS)
        // ========================================================
        function esDocValido(str) {
            if (!str) return false;
            const s = String(str).trim();
            if (!s || s === '-' || s === '–' || s === '—' || s.toUpperCase() === 'N/A') return false;
            const u = s.toUpperCase();
            if (u.includes('FECHA TENTATIVA') || u.includes('PENDIENTE CARGAR') || u.includes('SIN EVALUACION') || u.includes('NO EVALUADO') || u.includes('SUSPENDID')) return false;
            return true;
        }

        function discriminarDocumentos(texto) {
            if (!esDocValido(texto)) return [];
            const s = String(texto).trim();

            // Caso 1: Estructura general con paréntesis global, p.ej: Doc1 (Doc2) o Doc1 \n (Doc2)
            const matchParen = s.match(/^(.*?)\s*\((.*?)\)\s*$/s);
            if (matchParen) {
                const parte1 = matchParen[1].trim();
                const parte2 = matchParen[2].trim();
                const docs = [];

                if (esDocValido(parte1)) {
                    parte1.split('\n').map(l => l.trim()).filter(esDocValido).forEach(d => docs.push(d));
                }

                // Descartar notas aclaratorias que no constituyen documentos (ej: '(Remitido a GG, No notificado a EP)')
                const u2 = parte2.toUpperCase();
                const esComentario = u2.includes('REMITIDO') || u2.includes('NOTIFICADO') || u2.includes('PENDIENTE');
                const tieneDoc = /\d/.test(parte2) || u2.includes('SUNASS') || u2.includes('RDS') || u2.includes('RGG') || u2.includes('ID') || u2.includes('INF') || u2.includes('IOAJ');

                if (esDocValido(parte2) && !esComentario && tieneDoc) {
                    parte2.split('\n').map(l => l.trim()).filter(esDocValido).forEach(d => docs.push(d));
                }
                return docs;
            }

            // Caso 2: Documentos separados por salto de línea (\n) con o sin paréntesis por línea
            const lineas = s.split('\n').map(l => l.trim()).filter(esDocValido);
            const resultado = [];
            lineas.forEach(linea => {
                const m = linea.match(/^(.*?)\s*\((.*?)\)\s*$/);
                if (m) {
                    const p1 = m[1].trim();
                    const p2 = m[2].trim();
                    if (esDocValido(p1)) resultado.push(p1);
                    const u2 = p2.toUpperCase();
                    const esComentario = u2.includes('REMITIDO') || u2.includes('NOTIFICADO') || u2.includes('PENDIENTE');
                    const tieneDoc = /\d/.test(p2) || u2.includes('SUNASS') || u2.includes('RDS') || u2.includes('RGG') || u2.includes('ID') || u2.includes('INF') || u2.includes('IOAJ');
                    if (esDocValido(p2) && !esComentario && tieneDoc) {
                        resultado.push(p2);
                    }
                } else {
                    resultado.push(linea);
                }
            });
            return resultado;
        }

        function toggleResumenDocumentos() {
            const contenedor = document.getElementById('cuerpo-tarjetas-resumen');
            const miniResumen = document.getElementById('mini-resumen-colapsado');
            const txtBtn = document.getElementById('txt-toggle-resumen-docs');
            const icono = document.getElementById('icono-toggle-resumen-docs');
            if (!contenedor) return;

            const estaColapsado = contenedor.classList.contains('hidden');
            if (estaColapsado) {
                // Expandir
                contenedor.classList.remove('hidden');
                if (miniResumen) miniResumen.classList.add('hidden');
                if (txtBtn) txtBtn.textContent = 'Comprimir';
                if (icono) icono.classList.remove('rotate-180');
                localStorage.setItem('sunass_resumen_docs_colapsado', '0');
            } else {
                // Comprimir
                contenedor.classList.add('hidden');
                if (miniResumen) miniResumen.classList.remove('hidden');
                if (txtBtn) txtBtn.textContent = 'Expandir';
                if (icono) icono.classList.add('rotate-180');
                localStorage.setItem('sunass_resumen_docs_colapsado', '1');
            }
        }

        function aplicarEstadoGuardadoResumenDocs() {
            const colapsadoGuardado = localStorage.getItem('sunass_resumen_docs_colapsado') === '1';
            const contenedor = document.getElementById('cuerpo-tarjetas-resumen');
            const miniResumen = document.getElementById('mini-resumen-colapsado');
            const txtBtn = document.getElementById('txt-toggle-resumen-docs');
            const icono = document.getElementById('icono-toggle-resumen-docs');
            if (!contenedor) return;

            if (colapsadoGuardado) {
                contenedor.classList.add('hidden');
                if (miniResumen) miniResumen.classList.remove('hidden');
                if (txtBtn) txtBtn.textContent = 'Expandir';
                if (icono) icono.classList.add('rotate-180');
            } else {
                contenedor.classList.remove('hidden');
                if (miniResumen) miniResumen.classList.add('hidden');
                if (txtBtn) txtBtn.textContent = 'Comprimir';
                if (icono) icono.classList.remove('rotate-180');
            }
        }

        function actualizarTarjetasResumenInformes(stats, alcance) {
            const defaultStats = {
                fisc_ini: 0, fisc_fin: 0, fisc_inf: 0, fisc_comp: 0, fisc_med: 0,
                pas_inst: 0, pas_comp: 0, pas_rds: 0, pas_id: 0,
                rec_rds: 0, rec_recon: 0, rec_rgg: 0, rec_apel: 0,
                anios_evaluados: 0
            };
            const s = stats || defaultStats;

            const totalFisc = s.fisc_ini + s.fisc_fin + s.fisc_inf + s.fisc_comp + s.fisc_med;
            const totalPas = s.pas_inst + s.pas_comp + s.pas_rds + s.pas_id;
            const totalRec = s.rec_rds + s.rec_recon + s.rec_rgg + s.rec_apel;
            const totalGeneral = totalFisc + totalPas + totalRec;

            const setTxt = (id, val) => {
                const el = document.getElementById(id);
                if (el) el.textContent = typeof val === 'number' ? val.toLocaleString('es-PE') : val;
            };

            // 1. Tarjeta de Fiscalización
            setTxt('kpi-total-fiscalizacion', totalFisc);
            setTxt('kpi-fisc-iniciales', s.fisc_ini);
            setTxt('kpi-fisc-finales', s.fisc_fin);
            setTxt('kpi-fisc-fiscalizacion', s.fisc_inf);
            setTxt('kpi-fisc-complementarios', s.fisc_comp);
            setTxt('kpi-fisc-medidas', s.fisc_med);

            // 2. Tarjeta PAS
            setTxt('kpi-total-pas', totalPas);
            setTxt('kpi-pas-instruccion', s.pas_inst);
            setTxt('kpi-pas-complementarios', s.pas_comp);
            setTxt('kpi-pas-rds', s.pas_rds);
            setTxt('kpi-pas-decision', s.pas_id);

            // 3. Tarjeta Recursos Administrativos
            setTxt('kpi-total-recursos', totalRec);
            setTxt('kpi-rec-rds', s.rec_rds);
            setTxt('kpi-rec-reconsideracion', s.rec_recon);
            setTxt('kpi-rec-rgg', s.rec_rgg);
            setTxt('kpi-rec-apelacion', s.rec_apel);

            // 4. Tarjeta Total General / Resumen
            setTxt('kpi-total-general-docs', totalGeneral);
            setTxt('kpi-total-resumen-fisc', totalFisc);
            setTxt('kpi-total-resumen-pas', totalPas);
            setTxt('kpi-total-resumen-rec', totalRec);
            setTxt('kpi-total-resumen-suma', `${totalGeneral.toLocaleString('es-PE')} docs`);
            setTxt('kpi-total-anios-evaluados', `${s.anios_evaluados} reg.`);

            // Mini-cinta colapsada
            setTxt('mini-total-fisc', totalFisc);
            setTxt('mini-total-pas', totalPas);
            setTxt('mini-total-rec', totalRec);
            setTxt('mini-total-gral', totalGeneral);

            // Badge de alcance
            const badgeAlcance = document.getElementById('badge-resumen-alcance');
            if (badgeAlcance && alcance) {
                badgeAlcance.textContent = alcance;
                badgeAlcance.title = alcance;
            }
        }

        function renderizarMatrizInformes() {
            const tbody = document.getElementById('tabla-informes-cuerpo');
            if (!tbody) return;

            if (!db_informes || db_informes.length === 0) {
                tbody.innerHTML = '<tr><td colspan="13" class="text-center py-6 text-gray-400 italic">No hay registros de informes disponibles.</td></tr>';
                actualizarTarjetasResumenInformes(null, 'Sin datos');
                return;
            }

            // 1. Obtener filtros seleccionados en el panel de Informes
            let epsSeleccionadas = [];
            if (dropdownEpsMatrizInstance) {
                epsSeleccionadas = dropdownEpsMatrizInstance.getValores();
            }
            const regimenFiltro = document.getElementById('filtro-regimen-matriz') ? document.getElementById('filtro-regimen-matriz').value : '';
            const servicioFiltro = document.getElementById('filtro-servicio-matriz') ? document.getElementById('filtro-servicio-matriz').value : '';

            // Periodos seleccionados en el filtro múltiple de periodo
            let periodosFiltro = [];
            if (dropdownPeriodoMatrizInstance) {
                periodosFiltro = dropdownPeriodoMatrizInstance.getValores();
            }
            const queryRapidaMatriz = (document.getElementById('busqueda-rapida-matriz')?.value || '').trim().toLowerCase();
            const ordenRomanosCreciente = ['I PR', 'II PR', 'III PR', 'IV PR', 'V PR', 'VI PR', 'VII PR', 'VIII PR', 'IX PR', 'X PR'];
            const ordenServicios = ['Agua y Saneamiento', 'Aguas Subterráneas'];

            // Construir lista de todas las EPS disponibles en db_informes con códigos y etiquetas
            const mapTodasEps = new Map();
            db_informes.forEach(item => {
                const rawCod = String(item.Cod_EP || '').trim();
                if (!rawCod) return;
                const codPadded = normalizarCodigoEps(rawCod);
                let nombre = String(item.Nombre_EPS || '').trim();
                if (codPadded === '008') nombre = 'UE AGUA TUMBES';
                const numCod = parseInt(codPadded, 10);
                const etiqueta = `${codPadded}. ${nombre}`;
                if (!mapTodasEps.has(codPadded)) {
                    mapTodasEps.set(codPadded, {
                        cod: codPadded,
                        codPadded: codPadded,
                        num: isNaN(numCod) ? 9999 : numCod,
                        nombre: nombre,
                        etiqueta: etiqueta
                    });
                }
            });

            const todasEpsOrdenadas = Array.from(mapTodasEps.values()).sort((a, b) => a.num - b.num);

            const codigosSeleccionadosSet = new Set(
                (epsSeleccionadas && epsSeleccionadas.length > 0)
                    ? epsSeleccionadas.map(e => normalizarCodigoEps(e))
                    : []
            );

            // Precalcular periodos por (tipoServicio, periodo) para cada EPS que cumpla los filtros
            const bloquesEps = [];
            todasEpsOrdenadas.forEach(epsItem => {
                const codEps = epsItem.codPadded;
                if (codigosSeleccionadosSet.size > 0 && !codigosSeleccionadosSet.has(codEps)) return;
                if (regimenFiltro && obtenerRegimenEps(codEps) !== regimenFiltro) return;

                const filasEps = db_informes.filter(item => {
                    if (normalizarCodigoEps(item.Cod_EP) !== codEps) return false;
                    const srvNorm = normalizarTipoServicioDoc(item.Tipo_Servicio);
                    if (servicioFiltro && srvNorm !== normalizarTipoServicioDoc(servicioFiltro)) return false;
                    if (periodosFiltro && periodosFiltro.length > 0 && !periodosFiltro.includes(item.Periodo_Regulatorio)) return false;
                    if (queryRapidaMatriz) {
                        const textosDocs = [
                            item.Inf_Fisc_Inicial, item.Inf_Fisc_Final, item.Inf_Fiscalizacion,
                            item.Inf_Fisc_Complementario, item.Inf_Fisc_MedidasCorrectivas,
                            item.Inf_PAS_Instruccion, item.Inf_PAS_Complementario, item.Inf_PAS_Decision,
                            item.Recurso_Reconsideracion, item.Recurso_Apelacion
                        ].filter(Boolean).join(' ');
                        const blobMat = `${epsItem.codPadded} ${epsItem.nombre} ${item.Periodo_Regulatorio || ''} ${item.Año_Regulatorio || ''} ${item.Quinquenio || ''} ${item.Rango_Anio || ''} ${textosDocs}`.toLowerCase();
                        if (!blobMat.includes(queryRapidaMatriz)) return false;
                    }
                    return true;
                });

                if (filasEps.length === 0) return;

                const paresMap = new Map();
                filasEps.forEach(item => {
                    const srv = normalizarTipoServicioDoc(item.Tipo_Servicio);
                    const per = item.Periodo_Regulatorio;
                    if (!per) return;
                    const key = `${srv}|||${per}`;
                    if (!paresMap.has(key)) {
                        paresMap.set(key, { tipoServicio: srv, periodo: per, informes: [] });
                    }
                    paresMap.get(key).informes.push(item);
                });

                const paresOrdenados = Array.from(paresMap.values()).sort((a, b) => {
                    const idxSrvA = ordenServicios.indexOf(a.tipoServicio);
                    const idxSrvB = ordenServicios.indexOf(b.tipoServicio);
                    if (idxSrvA !== idxSrvB) return (idxSrvA !== -1 ? idxSrvA : 99) - (idxSrvB !== -1 ? idxSrvB : 99);
                    const idxPerA = ordenRomanosCreciente.indexOf(a.periodo);
                    const idxPerB = ordenRomanosCreciente.indexOf(b.periodo);
                    return (idxPerA !== -1 ? idxPerA : 99) - (idxPerB !== -1 ? idxPerB : 99);
                });

                const periodosData = paresOrdenados.map(({ tipoServicio, periodo, informes: informesPeriodo }) => {
                    const aniosBase = obtenerAniosBaseNums(codEps, periodo, tipoServicio).map(n => 'Año ' + n);
                    const ptYears = [...new Set(informesPeriodo.map(inf => inf.Año_Regulatorio).filter(a => a && a.startsWith('PT')))].sort((a, b) => {
                        const na = parseInt(a.replace(/\D/g, ''), 10) || 0;
                        const nb = parseInt(b.replace(/\D/g, ''), 10) || 0;
                        return na - nb;
                    });
                    const aniosOrdenados = [...aniosBase, ...ptYears];
                    const mapPorAnio = new Map();
                    informesPeriodo.forEach(inf => {
                        const a = inf.Año_Regulatorio;
                        if (a) mapPorAnio.set(a, inf);
                    });
                    const clavePeriodo = `${codEps}_${periodo}`;
                    const quinquenioPeriodo = (informesPeriodo.find(inf => inf.Quinquenio && inf.Quinquenio !== '') || {}).Quinquenio
                        || (tipoServicio !== 'Aguas Subterráneas' && typeof MAPA_QUINQUENIOS !== 'undefined' ? MAPA_QUINQUENIOS[clavePeriodo] : '')
                        || '';

                    return {
                        tipoServicio,
                        periodo,
                        aniosOrdenados,
                        mapPorAnio,
                        quinquenioPeriodo
                    };
                }).filter(pd => pd.aniosOrdenados.length > 0);

                if (periodosData.length > 0) {
                    bloquesEps.push({
                        epsItem,
                        periodosData
                    });
                }
            });

            // Actualizar título sobre la matriz con el nombre / conteo de las Empresas Prestadoras
            const tituloMatrizEps = document.getElementById('titulo-matriz-nombre-eps');
            if (tituloMatrizEps) {
                if (bloquesEps.length === 1) {
                    const e0 = bloquesEps[0].epsItem;
                    const sufijoServicio = servicioFiltro ? ` (${servicioFiltro})` : '';
                    tituloMatrizEps.textContent = `${e0.codPadded}. ${e0.nombre}${sufijoServicio}`;
                    tituloMatrizEps.title = e0.nombre + sufijoServicio;
                } else if (bloquesEps.length === todasEpsOrdenadas.length && !servicioFiltro && !regimenFiltro) {
                    tituloMatrizEps.textContent = `Todas las Empresas Prestadoras (${bloquesEps.length})`;
                    tituloMatrizEps.title = "Todas las Empresas Prestadoras";
                } else {
                    tituloMatrizEps.textContent = `${bloquesEps.length} Empresas Prestadoras`;
                    tituloMatrizEps.title = bloquesEps.map(b => b.epsItem.nombre).join(', ');
                }
            }

            const columnasDoc = [
                { txtKey: 'Inf_Fisc_Inicial', linkKey: 'Inf_Fisc_Inicial_Link' },
                { txtKey: 'Inf_Fisc_Final', linkKey: 'Inf_Fisc_Final_Link' },
                { txtKey: 'Inf_Fiscalizacion', linkKey: 'Inf_Fiscalizacion_Link' },
                { txtKey: 'Inf_Fisc_Complementario', linkKey: 'Inf_Fisc_Complementario_Link' },
                { txtKey: 'Inf_Fisc_MedidasCorrectivas', linkKey: 'Inf_Fisc_MedidasCorrectivas_Link' },
                { txtKey: 'Inf_PAS_Instruccion', linkKey: 'Inf_PAS_Instruccion_Link' },
                { txtKey: 'Inf_PAS_Complementario', linkKey: 'Inf_PAS_Complementario_Link' },
                { txtKey: 'Inf_PAS_Decision', linkKey: 'Inf_PAS_Decision_Link' },
                { txtKey: 'Recurso_Reconsideracion', linkKey: 'Recurso_Reconsideracion_Link' },
                { txtKey: 'Recurso_Apelacion', linkKey: 'Recurso_Apelacion_Link' }
            ];

            let html = '';
            let totalFilasGeneradas = 0;
            const statsDocs = {
                fisc_ini: 0, fisc_fin: 0, fisc_inf: 0, fisc_comp: 0, fisc_med: 0,
                pas_inst: 0, pas_comp: 0, pas_rds: 0, pas_id: 0,
                rec_rds: 0, rec_recon: 0, rec_rgg: 0, rec_apel: 0,
                anios_evaluados: 0
            };

            bloquesEps.forEach(({ epsItem, periodosData }, eIdx) => {
                const codEps = epsItem.codPadded;
                const nombreEps = epsItem.nombre;
                const esUltimaEps = (eIdx === bloquesEps.length - 1);

                const totalFilasEps = periodosData.reduce((acc, pd) => acc + pd.aniosOrdenados.length, 0);
                if (totalFilasEps === 0) return;

                let filaRelativaEps = 0;

                periodosData.forEach((pData, pIdx) => {
                    const { tipoServicio, periodo, aniosOrdenados, mapPorAnio, quinquenioPeriodo } = pData;
                    const esUltimoPeriodoEps = (pIdx === periodosData.length - 1);

                    aniosOrdenados.forEach((anio, aIdx) => {
                        const esUltimoAnioDelPeriodo = (aIdx === aniosOrdenados.length - 1);
                        const esFinDePeriodo = esUltimoAnioDelPeriodo && !esUltimoPeriodoEps;
                        const esFinDeEps = esUltimoPeriodoEps && esUltimoAnioDelPeriodo && !esUltimaEps;

                        let claseBorde = '';
                        if (esFinDeEps) claseBorde = 'fila-fin-eps';
                        else if (esFinDePeriodo) claseBorde = 'fila-fin-periodo';

                        const docObj = mapPorAnio.get(anio);

                        // Acumular conteo discriminado de documentos para las 4 tarjetas de resumen
                        if (docObj) {
                            statsDocs.anios_evaluados++;
                            statsDocs.fisc_ini += discriminarDocumentos(docObj.Inf_Fisc_Inicial).length;
                            statsDocs.fisc_fin += discriminarDocumentos(docObj.Inf_Fisc_Final).length;
                            statsDocs.fisc_inf += discriminarDocumentos(docObj.Inf_Fiscalizacion).length;
                            statsDocs.fisc_comp += discriminarDocumentos(docObj.Inf_Fisc_Complementario).length;
                            statsDocs.fisc_med += discriminarDocumentos(docObj.Inf_Fisc_MedidasCorrectivas).length;

                            statsDocs.pas_inst += discriminarDocumentos(docObj.Inf_PAS_Instruccion).length;
                            statsDocs.pas_comp += discriminarDocumentos(docObj.Inf_PAS_Complementario).length;
                            discriminarDocumentos(docObj.Inf_PAS_Decision).forEach(doc => {
                                if (doc.toUpperCase().includes('RDS')) statsDocs.pas_rds++;
                                else statsDocs.pas_id++;
                            });

                            discriminarDocumentos(docObj.Recurso_Reconsideracion).forEach(doc => {
                                const u = doc.toUpperCase();
                                if (u.includes('RDS')) statsDocs.rec_rds++;
                                else if (u.includes('RGG')) statsDocs.rec_rgg++;
                                else statsDocs.rec_recon++;
                            });

                            discriminarDocumentos(docObj.Recurso_Apelacion).forEach(doc => {
                                const u = doc.toUpperCase();
                                if (u.includes('RGG') || u.includes('RCD')) statsDocs.rec_rgg++;
                                else if (u.includes('RDS')) statsDocs.rec_rds++;
                                else statsDocs.rec_apel++;
                            });
                        }

                        const claveAnio = `${codEps}_${periodo}_${anio}`;
                        const rangoAnio = (docObj && docObj.Rango_Anio) 
                            ? docObj.Rango_Anio 
                            : ((tipoServicio !== 'Aguas Subterráneas' && typeof MAPA_RANGOS_ANIOS !== 'undefined' ? MAPA_RANGOS_ANIOS[claveAnio] : '') || '');

                        const estadoEval = (docObj && docObj.Estado_Evaluacion) ? String(docObj.Estado_Evaluacion).trim() : '';
                        const esSuspendido = estadoEval.toLowerCase().includes('suspend');
                        const claseFilaSuspendida = esSuspendido ? 'fila-suspendida' : '';

                        html += `<tr class="${claseBorde} ${claseFilaSuspendida}" ${esSuspendido ? 'title="Evaluación suspendida: No hubo evaluación de metas de gestión para este año regulatorio"' : ''}>`;

                        // Columna 1: Empresa Prestadora (celda unida con rowspan para todos los periodos y años de esta EPS)
                        if (filaRelativaEps === 0) {
                            const claseEpsFin = (!esUltimaEps) ? 'fin-de-eps' : '';
                            html += `
                                <td rowspan="${totalFilasEps}" class="col-matriz-eps ${claseEpsFin} text-center bg-slate-50 border-r border-slate-300 align-middle select-none px-3 py-3">
                                    <span class="inline-block px-1.5 py-0.5 rounded bg-blue-100 text-[#003366] text-[10px] font-black uppercase mb-1 tracking-wider border border-blue-200">
                                        ${codEps}
                                    </span>
                                    <span class="block font-bold text-xs text-slate-800 leading-snug break-words">
                                        ${escaparHtml(nombreEps)}
                                    </span>
                                </td>
                            `;
                        }

                        // Columna 2: Periodo Regulatorio (celda unida con rowspan para todos los años del mismo periodo)
                        if (aIdx === 0) {
                            let clasePeriodoFin = '';
                            if (esUltimoPeriodoEps && !esUltimaEps) {
                                clasePeriodoFin = 'fin-de-eps';
                            } else if (!esUltimoPeriodoEps) {
                                clasePeriodoFin = 'fin-de-periodo';
                            }
                            const badgeSubterraneas = tipoServicio === 'Aguas Subterráneas'
                                ? `<span class="inline-block text-[9.5px] text-cyan-800 bg-cyan-100/80 border border-cyan-200 rounded px-1 py-0.5 mt-1 font-bold leading-tight">Aguas Subterráneas</span>`
                                : '';
                            html += `
                                <td rowspan="${aniosOrdenados.length}" class="col-matriz-periodo ${clasePeriodoFin} text-center bg-slate-100 border-r border-slate-300 align-middle select-none px-2 py-3">
                                    <span class="block font-black text-sm text-[#003366]">${periodo}</span>
                                    ${quinquenioPeriodo ? `<span class="block text-xs text-slate-500 font-semibold tracking-tight mt-0.5 whitespace-nowrap">${quinquenioPeriodo}</span>` : ''}
                                    ${badgeSubterraneas}
                                </td>
                            `;
                        }

                        // Columna 3: Año Regulatorio
                        const badgeSuspendido = esSuspendido 
                            ? `<span class="inline-flex items-center gap-1 mt-1 px-1.5 py-0.5 bg-slate-300 text-slate-800 border border-slate-400 rounded text-[9.5px] font-black tracking-tight uppercase" title="Evaluación suspendida: No hubo evaluación de metas de gestión">
                                   ⏸ SUSPENDIDO
                               </span>`
                            : '';

                        html += `
                            <td class="col-matriz-anio text-center bg-slate-50 border-l border-r border-slate-300 select-none px-2 py-2">
                                <span class="block font-bold text-sm text-slate-800">${anio}</span>
                                ${rangoAnio ? `<span class="block text-xs text-slate-500 font-medium tracking-tight mt-0.5 whitespace-nowrap">${rangoAnio}</span>` : ''}
                                ${badgeSuspendido}
                            </td>
                        `;

                        // Las 10 columnas de documentos
                        columnasDoc.forEach(col => {
                            const texto = docObj ? docObj[col.txtKey] : null;
                            const link = docObj ? docObj[col.linkKey] : null;

                            if (texto && texto !== '-' && String(texto).trim() !== '') {
                                const esTentativa = String(texto).toUpperCase().includes('TENTATIV');

                                if (link && link.startsWith('http')) {
                                    const btnClass = esSuspendido
                                        ? "inline-flex items-center gap-1.5 px-3 py-1.5 bg-slate-200 hover:bg-slate-300 text-slate-700 hover:text-slate-900 border border-slate-300 rounded text-[13px] font-medium transition shadow-sm max-w-[215px] text-left leading-tight"
                                        : "inline-flex items-center gap-1.5 px-3 py-1.5 bg-blue-50 hover:bg-blue-100 text-blue-700 hover:text-blue-900 border border-blue-200 rounded text-[13px] font-bold transition shadow-sm max-w-[215px] text-left leading-tight";

                                    html += `
                                        <td class="text-center p-2 ${esSuspendido ? '' : 'bg-blue-50/20'}">
                                            <a href="${link}" target="_blank" rel="noopener noreferrer" 
                                               class="${btnClass}" 
                                               title="${escaparHtml(texto)}">
                                                <span class="text-sm">${esSuspendido ? '📁' : '📄'}</span>
                                                <span class="truncate">${escaparHtml(texto)}</span>
                                                <span class="text-xs ${esSuspendido ? 'text-slate-400' : 'text-blue-400'} font-bold">↗</span>
                                            </a>
                                        </td>
                                    `;
                                } else if (esTentativa) {
                                    html += `
                                        <td class="text-center p-2">
                                            <span class="inline-block px-2.5 py-1 ${esSuspendido ? 'bg-slate-200 text-slate-600 border-slate-300' : 'bg-amber-50/80 text-amber-800 border-amber-200'} border rounded text-xs font-semibold tracking-wide" title="${escaparHtml(texto)}">
                                                ⏳ ${escaparHtml(texto)}
                                            </span>
                                        </td>
                                    `;
                                } else {
                                    html += `
                                        <td class="text-center p-2 ${esSuspendido ? 'text-slate-500 font-medium' : 'text-slate-700 font-semibold'} text-[13px]">
                                            ${escaparHtml(texto)}
                                        </td>
                                    `;
                                }
                            } else {
                                html += `<td class="text-center ${esSuspendido ? 'text-slate-400 font-semibold' : 'text-gray-300'} text-xs">${esSuspendido ? '—' : '-'}</td>`;
                            }
                        });

                        html += '</tr>';
                        filaRelativaEps++;
                        totalFilasGeneradas++;
                    });
                });
            });

            // Actualizar tarjetas de resumen con los conteos discriminados de la selección actual
            let textoAlcance = '';
            if (bloquesEps.length === 1) {
                const e0 = bloquesEps[0].epsItem;
                const sufijoServicio = servicioFiltro ? ` (${servicioFiltro})` : '';
                textoAlcance = `${e0.codPadded}. ${e0.nombre}${sufijoServicio}`;
            } else if (bloquesEps.length === todasEpsOrdenadas.length && !servicioFiltro && !regimenFiltro) {
                textoAlcance = `Todas las Empresas Prestadoras (${bloquesEps.length})`;
            } else {
                textoAlcance = `${bloquesEps.length} EPS seleccionadas`;
            }
            if (regimenFiltro) textoAlcance += ` • ${regimenFiltro}`;
            if (servicioFiltro && bloquesEps.length !== 1) textoAlcance += ` • ${servicioFiltro}`;
            if (periodosFiltro && periodosFiltro.length > 0) {
                textoAlcance += ` • ${periodosFiltro.join(', ')}`;
            }
            actualizarTarjetasResumenInformes(statsDocs, textoAlcance);

            if (totalFilasGeneradas === 0) {
                tbody.innerHTML = '<tr><td colspan="13" class="text-center py-6 text-gray-400 italic">No se encontraron informes para la selección indicada.</td></tr>';
                return;
            }

            tbody.innerHTML = html;
        }


        function exportarMatrizExcel() {
            let epsSeleccionadas = [];
            if (dropdownEpsMatrizInstance) {
                epsSeleccionadas = dropdownEpsMatrizInstance.getValores();
            }
            const regimenFiltro = document.getElementById('filtro-regimen-matriz') ? document.getElementById('filtro-regimen-matriz').value : '';
            const servicioFiltro = document.getElementById('filtro-servicio-matriz') ? document.getElementById('filtro-servicio-matriz').value : '';

            let periodosFiltro = [];
            if (dropdownPeriodoMatrizInstance) {
                periodosFiltro = dropdownPeriodoMatrizInstance.getValores();
            }
            const ordenRomanosCreciente = ['I PR', 'II PR', 'III PR', 'IV PR', 'V PR', 'VI PR', 'VII PR', 'VIII PR', 'IX PR', 'X PR'];
            const ordenServicios = ['Agua y Saneamiento', 'Aguas Subterráneas'];

            const mapTodasEps = new Map();
            db_informes.forEach(item => {
                const rawCod = String(item.Cod_EP || '').trim();
                if (!rawCod) return;
                const codPadded = normalizarCodigoEps(rawCod);
                let nombre = String(item.Nombre_EPS || '').trim();
                if (codPadded === '008') nombre = 'UE AGUA TUMBES';
                const numCod = parseInt(codPadded, 10);
                const etiqueta = `${codPadded}. ${nombre}`;
                if (!mapTodasEps.has(codPadded)) {
                    mapTodasEps.set(codPadded, {
                        cod: codPadded,
                        codPadded: codPadded,
                        num: isNaN(numCod) ? 9999 : numCod,
                        nombre: nombre,
                        etiqueta: etiqueta
                    });
                }
            });

            const todasEpsOrdenadas = Array.from(mapTodasEps.values()).sort((a, b) => a.num - b.num);
            const codigosSeleccionadosSet = new Set(
                (epsSeleccionadas && epsSeleccionadas.length > 0)
                    ? epsSeleccionadas.map(e => normalizarCodigoEps(e))
                    : []
            );

            const filasExcel = [];

            // Fila 1: Encabezados de grupo
            filasExcel.push([
                'Empresa Prestadora',
                'Periodo Regulatorio',
                'Año Regulatorio',
                'Etapa de Fiscalización', '', '', '', '',
                'Procedimiento Administrativo Sancionador (PAS)', '', '',
                'Recursos Administrativos', ''
            ]);

            // Fila 2: Sub-encabezados de columna
            filasExcel.push([
                'Empresa',
                'Periodo',
                'Año',
                'Inf. Inicial',
                'Inf. Final',
                'Inf. Fiscalización',
                'Complementario',
                'Medidas Correctivas',
                'Instrucción',
                'Complementario',
                'Decisión (RDS)',
                'Reconsideración',
                'Apelación'
            ]);

            const columnasDoc = [
                { txtKey: 'Inf_Fisc_Inicial', linkKey: 'Inf_Fisc_Inicial_Link' },
                { txtKey: 'Inf_Fisc_Final', linkKey: 'Inf_Fisc_Final_Link' },
                { txtKey: 'Inf_Fiscalizacion', linkKey: 'Inf_Fiscalizacion_Link' },
                { txtKey: 'Inf_Fisc_Complementario', linkKey: 'Inf_Fisc_Complementario_Link' },
                { txtKey: 'Inf_Fisc_MedidasCorrectivas', linkKey: 'Inf_Fisc_MedidasCorrectivas_Link' },
                { txtKey: 'Inf_PAS_Instruccion', linkKey: 'Inf_PAS_Instruccion_Link' },
                { txtKey: 'Inf_PAS_Complementario', linkKey: 'Inf_PAS_Complementario_Link' },
                { txtKey: 'Inf_PAS_Decision', linkKey: 'Inf_PAS_Decision_Link' },
                { txtKey: 'Recurso_Reconsideracion', linkKey: 'Recurso_Reconsideracion_Link' },
                { txtKey: 'Recurso_Apelacion', linkKey: 'Recurso_Apelacion_Link' }
            ];

            const hipervinculos = [];

            todasEpsOrdenadas.forEach(epsItem => {
                const codEps = epsItem.codPadded;
                const nombreEps = epsItem.nombre;
                if (codigosSeleccionadosSet.size > 0 && !codigosSeleccionadosSet.has(codEps)) return;
                if (regimenFiltro && obtenerRegimenEps(codEps) !== regimenFiltro) return;

                const filasEps = db_informes.filter(item => {
                    if (normalizarCodigoEps(item.Cod_EP) !== codEps) return false;
                    const srvNorm = normalizarTipoServicioDoc(item.Tipo_Servicio);
                    if (servicioFiltro && srvNorm !== normalizarTipoServicioDoc(servicioFiltro)) return false;
                    if (periodosFiltro && periodosFiltro.length > 0 && !periodosFiltro.includes(item.Periodo_Regulatorio)) return false;
                    if (queryRapidaMatriz) {
                        const textosDocs = [
                            item.Inf_Fisc_Inicial, item.Inf_Fisc_Final, item.Inf_Fiscalizacion,
                            item.Inf_Fisc_Complementario, item.Inf_Fisc_MedidasCorrectivas,
                            item.Inf_PAS_Instruccion, item.Inf_PAS_Complementario, item.Inf_PAS_Decision,
                            item.Recurso_Reconsideracion, item.Recurso_Apelacion
                        ].filter(Boolean).join(' ');
                        const blobMat = `${epsItem.codPadded} ${epsItem.nombre} ${item.Periodo_Regulatorio || ''} ${item.Año_Regulatorio || ''} ${item.Quinquenio || ''} ${item.Rango_Anio || ''} ${textosDocs}`.toLowerCase();
                        if (!blobMat.includes(queryRapidaMatriz)) return false;
                    }
                    return true;
                });

                if (filasEps.length === 0) return;

                const paresMap = new Map();
                filasEps.forEach(item => {
                    const srv = normalizarTipoServicioDoc(item.Tipo_Servicio);
                    const per = item.Periodo_Regulatorio;
                    if (!per) return;
                    const key = `${srv}|||${per}`;
                    if (!paresMap.has(key)) {
                        paresMap.set(key, { tipoServicio: srv, periodo: per, informes: [] });
                    }
                    paresMap.get(key).informes.push(item);
                });

                const paresOrdenados = Array.from(paresMap.values()).sort((a, b) => {
                    const idxSrvA = ordenServicios.indexOf(a.tipoServicio);
                    const idxSrvB = ordenServicios.indexOf(b.tipoServicio);
                    if (idxSrvA !== idxSrvB) return (idxSrvA !== -1 ? idxSrvA : 99) - (idxSrvB !== -1 ? idxSrvB : 99);
                    const idxPerA = ordenRomanosCreciente.indexOf(a.periodo);
                    const idxPerB = ordenRomanosCreciente.indexOf(b.periodo);
                    return (idxPerA !== -1 ? idxPerA : 99) - (idxPerB !== -1 ? idxPerB : 99);
                });

                paresOrdenados.forEach(({ tipoServicio, periodo, informes: informesPeriodo }) => {
                    const aniosBase = obtenerAniosBaseNums(codEps, periodo, tipoServicio).map(n => 'Año ' + n);
                    const ptYears = [...new Set(informesPeriodo.map(inf => inf.Año_Regulatorio).filter(a => a && a.startsWith('PT')))].sort((a, b) => {
                        const na = parseInt(a.replace(/\D/g, ''), 10) || 0;
                        const nb = parseInt(b.replace(/\D/g, ''), 10) || 0;
                        return na - nb;
                    });
                    const aniosOrdenados = [...aniosBase, ...ptYears];

                    const mapPorAnio = new Map();
                    informesPeriodo.forEach(inf => {
                        const a = inf.Año_Regulatorio;
                        if (a) mapPorAnio.set(a, inf);
                    });

                    const clavePeriodo = `${codEps}_${periodo}`;
                    const quinquenioPeriodo = (informesPeriodo.find(inf => inf.Quinquenio && inf.Quinquenio !== '') || {}).Quinquenio
                        || (tipoServicio !== 'Aguas Subterráneas' && typeof MAPA_QUINQUENIOS !== 'undefined' ? MAPA_QUINQUENIOS[clavePeriodo] : '')
                        || '';

                    aniosOrdenados.forEach(anio => {
                        const docObj = mapPorAnio.get(anio);
                        const claveAnio = `${codEps}_${periodo}_${anio}`;
                        const rangoAnio = (docObj && docObj.Rango_Anio) 
                            ? docObj.Rango_Anio 
                            : ((tipoServicio !== 'Aguas Subterráneas' && typeof MAPA_RANGOS_ANIOS !== 'undefined' ? MAPA_RANGOS_ANIOS[claveAnio] : '') || '');
                        const estadoEval = (docObj && docObj.Estado_Evaluacion) ? String(docObj.Estado_Evaluacion).trim() : '';
                        const esSuspendido = estadoEval.toLowerCase().includes('suspend');

                        const sufijoServicio = tipoServicio === 'Aguas Subterráneas' ? ` [${tipoServicio}]` : '';
                        const textoEmpresa = `${codEps}. ${nombreEps}${sufijoServicio}`;
                        const textoPeriodo = quinquenioPeriodo ? `${periodo} (${quinquenioPeriodo})` : periodo;
                        const textoAnio = `${anio}${rangoAnio ? ' (' + rangoAnio + ')' : ''}${esSuspendido ? ' [SUSPENDIDO]' : ''}`;

                        const filaActualIdx = filasExcel.length;
                        const filaDatos = [
                            textoEmpresa,
                            textoPeriodo,
                            textoAnio
                        ];

                        columnasDoc.forEach((col, colOffset) => {
                            const cIdx = 3 + colOffset;
                            const texto = docObj ? docObj[col.txtKey] : null;
                            const link = docObj ? docObj[col.linkKey] : null;

                            if (texto && texto !== '-' && String(texto).trim() !== '') {
                                const textoLimpio = String(texto).trim();
                                filaDatos.push(textoLimpio);
                                if (link && typeof link === 'string' && link.startsWith('http')) {
                                    hipervinculos.push({ r: filaActualIdx, c: cIdx, target: link.trim() });
                                }
                            } else {
                                filaDatos.push('-');
                            }
                        });

                        filasExcel.push(filaDatos);
                    });
                });
            });

            if (filasExcel.length <= 2) {
                mostrarToast("No hay datos para exportar con los filtros actuales.", "warning");
                return;
            }

            const fecha = new Date().toISOString().slice(0, 10).replace(/-/g, "");

            if (typeof XLSX !== 'undefined') {
                const ws = XLSX.utils.aoa_to_sheet(filasExcel);
                // Merges de encabezados
                ws['!merges'] = [
                    { s: { r: 0, c: 0 }, e: { r: 1, c: 0 } }, // Empresa
                    { s: { r: 0, c: 1 }, e: { r: 1, c: 1 } }, // Periodo
                    { s: { r: 0, c: 2 }, e: { r: 1, c: 2 } }, // Año
                    { s: { r: 0, c: 3 }, e: { r: 0, c: 7 } }, // Etapa de Fiscalización
                    { s: { r: 0, c: 8 }, e: { r: 0, c: 10 } }, // Etapa PAS
                    { s: { r: 0, c: 11 }, e: { r: 0, c: 12 } } // Recursos Administrativos
                ];

                // Inyectar hipervínculos a los documentos digitales
                hipervinculos.forEach(h => {
                    const cellRef = XLSX.utils.encode_cell({ r: h.r, c: h.c });
                    if (ws[cellRef]) {
                        ws[cellRef].l = { Target: h.target, Tooltip: h.target };
                    }
                });

                // Anchos óptimos para visualización cómoda en Excel
                ws['!cols'] = [
                    { wch: 34 }, // Empresa
                    { wch: 22 }, // Periodo
                    { wch: 22 }, // Año
                    { wch: 22 }, // Inf. Inicial
                    { wch: 22 }, // Inf. Final
                    { wch: 26 }, // Inf. Fiscalización
                    { wch: 22 }, // Complementario Fisc
                    { wch: 24 }, // Medidas Correctivas
                    { wch: 22 }, // Instrucción PAS
                    { wch: 22 }, // Complementario PAS
                    { wch: 26 }, // Decisión PAS (RDS)
                    { wch: 22 }, // Reconsideración
                    { wch: 22 }  // Apelación
                ];

                const wb = XLSX.utils.book_new();
                XLSX.utils.book_append_sheet(wb, ws, "Matriz_Informes");
                XLSX.writeFile(wb, `Matriz_Informes_Resoluciones_SUNASS_${fecha}.xlsx`);
                if (typeof mostrarToast === 'function') mostrarToast('Matriz de Informes exportada a Excel.', 'success');
            } else {
                // Fallback CSV
                let csvContent = "\uFEFF";
                filasExcel.forEach(fila => {
                    csvContent += fila.map(v => `"${String(v !== undefined && v !== null ? v : '').replace(/"/g, '""')}"`).join(";") + "\n";
                });
                const blob = new Blob([csvContent], { type: 'text/csv;charset=utf-8;' });
                const link = document.createElement("a");
                link.setAttribute("href", URL.createObjectURL(blob));
                link.setAttribute("download", `Matriz_Informes_Resoluciones_SUNASS_${fecha}.csv`);
                link.style.visibility = 'hidden';
                document.body.appendChild(link);
                link.click();
                document.body.removeChild(link);
            }
        }

