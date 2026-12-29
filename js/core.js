// =========================================================================
// CORE: Estado global, utilidades, índices en memoria y dropdowns Power BI
// =========================================================================
        let db_global = [];
        let db_informes = [];
        let miGraficoICG = null;
        let misGraficosICI = [];
        let dashboardIniciado = false;
        let etapaSeleccionadaGlobal = 'RESULTADO_ACTUAL';
        
        // Configuración de las columnas para el Creador de Reportes (Orientado exclusivamente a ICG por Etapas)
        const TODAS_LAS_COLUMNAS = [
            { id: 'Cod_EP', nombre: 'Cód EPS', activa: true },
            { id: 'Nombre_EPS', nombre: 'Nombre EPS', activa: true },
            { id: 'Departamento', nombre: 'Departamento', activa: false },
            { id: 'Tamano_EPS', nombre: 'Tamaño EPS', activa: false },
            { id: 'Tipo_Servicio', nombre: 'Tipo de Servicio', activa: false },
            { id: 'Periodo_Regulatorio', nombre: 'Periodo', activa: false },
            { id: 'Quinquenio', nombre: 'Rango Periodo', activa: true },
            { id: 'Año_Regulatorio', nombre: 'Año / Periodo', activa: true },
            { id: 'Rango_Anio', nombre: 'Rango Año', activa: true },
            { id: 'ICG_FISCALIZACION', nombre: 'FISCALIZACIÓN', activa: true, esEtapaIcg: true },
            { id: 'ICG_INSTRUCCION', nombre: 'INSTRUCCIÓN', activa: true, esEtapaIcg: true },
            { id: 'ICG_DECISION', nombre: 'DECISIÓN', activa: true, esEtapaIcg: true },
            { id: 'ICG_RECONSIDERACION', nombre: 'RECONSIDERACIÓN', activa: true, esEtapaIcg: true },
            { id: 'ICG_APELACION', nombre: 'APELACIÓN', activa: true, esEtapaIcg: true },
            { id: 'ICG_RESULTADO_ACTUAL', nombre: 'RESULTADO ACTUAL', activa: true, esEtapaIcg: true },
            { id: 'Informe_Etapa', nombre: 'Informe / Resolución', activa: true },
            { id: 'Informe_Etapa_Link', nombre: 'Enlace Web', activa: false }
        ];

        // =========================================================================
        // MAPEO Y ESTRUCTURA DE INFORMES Y RESOLUCIONES POR AÑO REGULATORIO
        // =========================================================================
        // Orden procesal cronológico oficial para concatenar documentos en el reporte
        const ETAPAS_INFORMES = [
            { txtKey: 'Inf_Fisc_Inicial', linkKey: 'Inf_Fisc_Inicial_Link', etapa: 'Fiscalización Inicial' },
            { txtKey: 'Inf_Fisc_Final', linkKey: 'Inf_Fisc_Final_Link', etapa: 'Fiscalización Final' },
            { txtKey: 'Inf_Fiscalizacion', linkKey: 'Inf_Fiscalizacion_Link', etapa: 'Fiscalización' },
            { txtKey: 'Inf_Fisc_Complementario', linkKey: 'Inf_Fisc_Complementario_Link', etapa: 'Fisc. Complementario' },
            { txtKey: 'Inf_Fisc_MedidasCorrectivas', linkKey: 'Inf_Fisc_MedidasCorrectivas_Link', etapa: 'Medidas Correctivas' },
            { txtKey: 'Inf_PAS_Instruccion', linkKey: 'Inf_PAS_Instruccion_Link', etapa: 'PAS Instrucción' },
            { txtKey: 'Inf_PAS_Complementario', linkKey: 'Inf_PAS_Complementario_Link', etapa: 'PAS Complementario' },
            { txtKey: 'Inf_PAS_Decision', linkKey: 'Inf_PAS_Decision_Link', etapa: 'PAS Decisión' },
            { txtKey: 'Recurso_Reconsideracion', linkKey: 'Recurso_Reconsideracion_Link', etapa: 'Recurso Reconsideración' },
            { txtKey: 'Recurso_Apelacion', linkKey: 'Recurso_Apelacion_Link', etapa: 'Recurso Apelación' }
        ];

        const mapaInformesLookup = new Map();

        function escaparHtml(str) {
            if (str === null || str === undefined) return '';
            return String(str)
                .replace(/&/g, '&amp;')
                .replace(/</g, '&lt;')
                .replace(/>/g, '&gt;')
                .replace(/"/g, '&quot;')
                .replace(/'/g, '&#039;');
        }

        function normalizarCodigoEps(val) {
            if (val === null || val === undefined) return '';
            const str = String(val).trim();
            if (str.toUpperCase().includes('TUMBES')) return '008';
            const primerSegmento = str.split(/[.|-]/)[0].trim();
            const digitos = primerSegmento.replace(/\D/g, '');
            if (digitos !== '') {
                const num = parseInt(digitos, 10);
                if (num === 8052) return '008';
                return String(num).padStart(3, '0');
            }
            return str;
        }

        function generarClaveInforme(codEp, periodo, anio, tipoServicio) {
            const codNorm = normalizarCodigoEps(codEp);
            const srv = (tipoServicio && String(tipoServicio).trim() !== '') ? String(tipoServicio).trim() : 'Agua y Saneamiento';
            return `${codNorm}_${String(periodo || '').trim()}_${String(anio || '').trim()}_${srv}`;
        }

        function construirMapaInformes() {
            mapaInformesLookup.clear();
            if (!db_informes || !Array.isArray(db_informes)) return;
            
            db_informes.forEach(item => {
                const srv = item.Tipo_Servicio || 'Agua y Saneamiento';
                const key = generarClaveInforme(item.Cod_EP, item.Periodo_Regulatorio, item.Año_Regulatorio, srv);
                mapaInformesLookup.set(key, item);
                const fallbackKey = `${normalizarCodigoEps(item.Cod_EP)}_${String(item.Periodo_Regulatorio || '').trim()}_${String(item.Año_Regulatorio || '').trim()}`;
                if (!mapaInformesLookup.has(fallbackKey)) {
                    mapaInformesLookup.set(fallbackKey, item);
                }
            });
        }

        function obtenerInformesDelAnio(fila) {
            if (!fila) return [];
            const key = generarClaveInforme(fila.Cod_EP, fila.Periodo_Regulatorio, fila.Año_Regulatorio, fila.Tipo_Servicio);
            const fallbackKey = `${normalizarCodigoEps(fila.Cod_EP)}_${String(fila.Periodo_Regulatorio || '').trim()}_${String(fila.Año_Regulatorio || '').trim()}`;
            const registroDoc = mapaInformesLookup.get(key) || mapaInformesLookup.get(fallbackKey);
            if (!registroDoc) return [];

            const listaDocs = [];
            ETAPAS_INFORMES.forEach(etapa => {
                const valorTexto = registroDoc[etapa.txtKey];
                if (valorTexto && typeof valorTexto === 'string' && valorTexto.trim() !== '' && valorTexto.trim() !== '-') {
                    const valorLink = registroDoc[etapa.linkKey];
                    listaDocs.push({
                        texto: valorTexto.trim(),
                        link: (valorLink && typeof valorLink === 'string' && valorLink.startsWith('http')) ? valorLink.trim() : null,
                        etapa: etapa.etapa
                    });
                }
            });

            return listaDocs;
        }

        function obtenerQuinquenioFila(fila) {
            if (!fila) return '-';
            const codEps = normalizarCodigoEps(fila.Cod_EP);
            const periodo = String(fila.Periodo_Regulatorio || '').trim();
            const anio = String(fila.Año_Regulatorio || '').trim();
            if (!codEps || !periodo) return '-';

            const key = generarClaveInforme(fila.Cod_EP, periodo, anio, fila.Tipo_Servicio);
            const fallbackKey = `${codEps}_${periodo}_${anio}`;
            const registroDoc = mapaInformesLookup.get(key) || mapaInformesLookup.get(fallbackKey);
            if (registroDoc && registroDoc.Quinquenio && String(registroDoc.Quinquenio).trim() !== '') {
                return String(registroDoc.Quinquenio).trim();
            }

            const clavePR = `${codEps}_${periodo}`;
            if (typeof MAPA_QUINQUENIOS !== 'undefined' && MAPA_QUINQUENIOS[clavePR]) {
                return String(MAPA_QUINQUENIOS[clavePR]).trim();
            }

            if (db_informes && Array.isArray(db_informes)) {
                const infMatch = db_informes.find(i => normalizarCodigoEps(i.Cod_EP) === codEps && i.Periodo_Regulatorio === periodo && i.Quinquenio);
                if (infMatch && infMatch.Quinquenio) return String(infMatch.Quinquenio).trim();
            }

            if (typeof db_estudios_tarifarios !== 'undefined' && Array.isArray(db_estudios_tarifarios)) {
                const etMatch = db_estudios_tarifarios.find(e => normalizarCodigoEps(e.cod_ep) === codEps && e.periodo === periodo && e.quinquenio);
                if (etMatch && etMatch.quinquenio) return String(etMatch.quinquenio).trim();
            }

            return '-';
        }

        function obtenerRangoAnioFila(fila) {
            if (!fila) return '-';
            const codEps = normalizarCodigoEps(fila.Cod_EP);
            const periodo = String(fila.Periodo_Regulatorio || '').trim();
            const anio = String(fila.Año_Regulatorio || '').trim();
            if (!codEps || !periodo || !anio) return '-';

            const key = generarClaveInforme(fila.Cod_EP, periodo, anio, fila.Tipo_Servicio);
            const fallbackKey = `${codEps}_${periodo}_${anio}`;
            const registroDoc = mapaInformesLookup.get(key) || mapaInformesLookup.get(fallbackKey);
            if (registroDoc && registroDoc.Rango_Anio && String(registroDoc.Rango_Anio).trim() !== '') {
                return String(registroDoc.Rango_Anio).trim();
            }

            const claveAn = `${codEps}_${periodo}_${anio}`;
            const srv = (fila.Tipo_Servicio && String(fila.Tipo_Servicio).trim() !== '') ? String(fila.Tipo_Servicio).trim() : 'Agua y Saneamiento';
            const claveAnSrv = `${codEps}_${periodo}_${anio}_${srv}`;
            if (typeof MAPA_RANGOS_ANIOS !== 'undefined') {
                if (MAPA_RANGOS_ANIOS[claveAnSrv]) return String(MAPA_RANGOS_ANIOS[claveAnSrv]).trim();
                if (MAPA_RANGOS_ANIOS[claveAn]) return String(MAPA_RANGOS_ANIOS[claveAn]).trim();
            }

            if (db_informes && Array.isArray(db_informes)) {
                const infMatch = db_informes.find(i => normalizarCodigoEps(i.Cod_EP) === codEps && i.Periodo_Regulatorio === periodo && i.Año_Regulatorio === anio && i.Rango_Anio);
                if (infMatch && infMatch.Rango_Anio) return String(infMatch.Rango_Anio).trim();
            }

            return '-';
        }



        // =========================================================================
        // FUNCIONES AUXILIARES PARA FILTROS DOCUMENTALES (RÉGIMEN, SERVICIO, PERIODO)
        // =========================================================================

        function normalizarTipoServicioDoc(srv) {
            if (!srv) return 'Agua y Saneamiento';
            return String(srv).toLowerCase().includes('subterr') ? 'Aguas Subterráneas' : 'Agua y Saneamiento';
        }

        function normalizarPeriodoBaseDoc(per) {
            if (!per) return '';
            return String(per).replace(/\s*-\s*C$/i, '').trim();
        }

        // Índices en memoria para acelerar filtros y cambios de vista
        let indiceGlobalPorEpsPeriodo = new Map();
        let indiceGlobalPorEps = new Map();
        let registrosIcgGlobal = [];
        let mapaRegimenEps = new Map();
        let reporteInicializado = false;

        function construirIndicesGlobales() {
            indiceGlobalPorEpsPeriodo = new Map();
            indiceGlobalPorEps = new Map();
            registrosIcgGlobal = [];
            mapaRegimenEps = new Map();

            if (Array.isArray(db_global)) {
                for (let i = 0; i < db_global.length; i++) {
                    const fila = db_global[i];
                    const cod = normalizarCodigoEps(fila.Cod_EP);
                    if (cod) {
                        if (!indiceGlobalPorEps.has(cod)) {
                            indiceGlobalPorEps.set(cod, fila);
                        }
                        const per = String(fila.Periodo_Regulatorio || '').trim();
                        const clave = `${cod}|${per}`;
                        let arr = indiceGlobalPorEpsPeriodo.get(clave);
                        if (!arr) {
                            arr = [];
                            indiceGlobalPorEpsPeriodo.set(clave, arr);
                        }
                        arr.push(fila);
                    }

                    const idMeta = String(fila.ID_Meta_General || '').trim().toUpperCase();
                    const metaPrinc = String(fila.Meta_Principal || '').trim().toUpperCase();
                    if (idMeta === 'ICG' || metaPrinc.includes('ÍNDICE DE CUMPLIMIENTO GLOBAL') || metaPrinc.includes('INDICE DE CUMPLIMIENTO GLOBAL')) {
                        const anio = String(fila.Año_Regulatorio || '').trim();
                        if (anio && anio !== 'Año Base' && anio !== 'Acumulado') {
                            registrosIcgGlobal.push(fila);
                        }
                    }
                }
            }

            if (typeof db_estudios_tarifarios !== 'undefined' && Array.isArray(db_estudios_tarifarios)) {
                db_estudios_tarifarios.forEach(x => {
                    const cod = normalizarCodigoEps(x.cod_ep);
                    if (cod && x.regimen && !mapaRegimenEps.has(cod)) {
                        mapaRegimenEps.set(cod, String(x.regimen).trim());
                    }
                });
            }
            if (typeof db_resoluciones_cd !== 'undefined' && Array.isArray(db_resoluciones_cd)) {
                db_resoluciones_cd.forEach(x => {
                    const cod = normalizarCodigoEps(x.cod_ep);
                    if (cod && x.regimen && !mapaRegimenEps.has(cod)) {
                        mapaRegimenEps.set(cod, String(x.regimen).trim());
                    }
                });
            }
        }

        function obtenerRegimenEps(codEps) {
            const cod = normalizarCodigoEps(codEps);
            if (!cod) return '';
            if (mapaRegimenEps.has(cod)) return mapaRegimenEps.get(cod);
            if (typeof db_estudios_tarifarios !== 'undefined' && Array.isArray(db_estudios_tarifarios)) {
                const matchEt = db_estudios_tarifarios.find(x => normalizarCodigoEps(x.cod_ep) === cod && x.regimen);
                if (matchEt) {
                    const reg = String(matchEt.regimen).trim();
                    mapaRegimenEps.set(cod, reg);
                    return reg;
                }
            }
            if (typeof db_resoluciones_cd !== 'undefined' && Array.isArray(db_resoluciones_cd)) {
                const matchRcd = db_resoluciones_cd.find(x => normalizarCodigoEps(x.cod_ep) === cod && x.regimen);
                if (matchRcd) {
                    const reg = String(matchRcd.regimen).trim();
                    mapaRegimenEps.set(cod, reg);
                    return reg;
                }
            }
            return '';
        }

        // =========================================================================

        let dropdownEpsTableroInstance = null;
        let dropdownEpsMatrizInstance = null;
        let dropdownPeriodoMatrizInstance = null;
        let dropdownEpsReportesInstance = null;
        let dropdownDeptoReportesInstance = null;
        let dropdownMetaReportesInstance = null;
        let dropdownEpsEstudiosInstance = null;
        let dropdownPeriodoEstudiosInstance = null;
        let dropdownEpsRcdInstance = null;
        let dropdownPeriodoRcdInstance = null;
        let dropdownTipoRcdInstance = null;
        let dropdownEpsGanttInstance = null;

        function crearDropdownPowerBI({
            idContenedor,
            idTrigger,
            idLabel,
            idArrow,
            idMenu,
            idInput,
            idBtnLimpiar,
            idLista,
            opciones, // Array de { value, label, searchText }
            esMultiple = false,
            permitirTodas = false,
            textoTodas = "Todas",
            textoPlaceholder = "Seleccionar...",
            valorInicial = "",
            onSelect
        }) {
            const contenedor = document.getElementById(idContenedor);
            const btnTrigger = document.getElementById(idTrigger);
            const lblTrigger = document.getElementById(idLabel);
            const arrow = document.getElementById(idArrow);
            const menu = document.getElementById(idMenu);
            const inputBuscar = document.getElementById(idInput);
            const btnLimpiar = document.getElementById(idBtnLimpiar);
            const listaEl = document.getElementById(idLista);

            if (!contenedor || !btnTrigger || !menu || !inputBuscar || !listaEl) return null;

            let valorSeleccionado = !esMultiple ? (valorInicial || "") : "";
            let valoresSeleccionados = new Set(
                esMultiple 
                    ? (Array.isArray(valorInicial) ? valorInicial : (valorInicial ? [valorInicial] : []))
                    : []
            );
            let filtroQuery = "";

            const normalizar = (txt) => (txt || '').toString().toLowerCase().normalize("NFD").replace(/[\u0300-\u036f]/g, "");

            function actualizarTextoGatillo() {
                if (esMultiple) {
                    if (valoresSeleccionados.size === 0) {
                        lblTrigger.innerText = textoTodas;
                        lblTrigger.title = textoTodas;
                    } else if (valoresSeleccionados.size === 1) {
                        const val = Array.from(valoresSeleccionados)[0];
                        const opc = opciones.find(o => o.value === val);
                        const txt = opc ? opc.label : val;
                        lblTrigger.innerText = txt;
                        lblTrigger.title = txt;
                    } else {
                        const sufijo = textoTodas.toLowerCase().endsWith('os') ? 'seleccionados' : 'seleccionadas';
                        lblTrigger.innerText = `${valoresSeleccionados.size} ${sufijo}`;
                        const nombres = Array.from(valoresSeleccionados).map(v => {
                            const o = opciones.find(x => x.value === v);
                            return o ? o.label : v;
                        }).join(', ');
                        lblTrigger.title = nombres;
                    }
                } else {
                    if (permitirTodas && (!valorSeleccionado || valorSeleccionado === "TODAS" || valorSeleccionado === "Todas")) {
                        lblTrigger.innerText = textoTodas;
                        lblTrigger.title = textoTodas;
                    } else {
                        const opc = opciones.find(o => o.value === valorSeleccionado);
                        if (opc) {
                            lblTrigger.innerText = opc.label;
                            lblTrigger.title = opc.label;
                        } else if (valorSeleccionado) {
                            lblTrigger.innerText = valorSeleccionado;
                            lblTrigger.title = valorSeleccionado;
                        } else {
                            lblTrigger.innerText = permitirTodas ? textoTodas : textoPlaceholder;
                        }
                    }
                }
            }

            function renderizarOpciones() {
                const q = normalizar(filtroQuery).trim();
                let html = '';

                // Opción "Todas" / "Todos"
                if (permitirTodas) {
                    const coincideTodas = !q || normalizar(textoTodas).includes(q) || normalizar("todas").includes(q) || normalizar("todos").includes(q);
                    if (coincideTodas) {
                        const esTodasSeleccionada = esMultiple 
                            ? (valoresSeleccionados.size === 0)
                            : (!valorSeleccionado || valorSeleccionado === "TODAS" || valorSeleccionado === "Todas");
                        
                        html += `
                            <div class="opcion-pbi px-3 py-2 hover:bg-blue-50/80 cursor-pointer flex items-center gap-2.5 transition text-slate-700 select-none ${esTodasSeleccionada ? 'bg-blue-50/60 font-bold' : ''}" data-val="__TODAS__">
                                <div class="w-3.5 h-3.5 rounded-xs border ${esTodasSeleccionada ? 'border-blue-600 bg-blue-600 text-white' : 'border-slate-400 bg-white'} flex items-center justify-center shrink-0 text-[10px] font-black transition">
                                    ${esTodasSeleccionada ? '✓' : ''}
                                </div>
                                <span class="truncate text-xs ${esTodasSeleccionada ? 'font-bold text-blue-900' : 'text-slate-800 font-medium'}">${textoTodas}</span>
                            </div>
                        `;
                    }
                }

                // Filtrar opciones
                const opcionesFiltradas = opciones.filter(opc => {
                    if (!q) return true;
                    return normalizar(opc.searchText || opc.label).includes(q);
                });

                if (opcionesFiltradas.length === 0 && (!permitirTodas || q)) {
                    html += `<div class="p-4 text-center text-slate-400 italic text-xs">No se encontraron coincidencias</div>`;
                } else {
                    opcionesFiltradas.forEach(opc => {
                        const esSeleccionada = esMultiple
                            ? valoresSeleccionados.has(opc.value)
                            : (valorSeleccionado === opc.value);

                        html += `
                            <div class="opcion-pbi px-3 py-2 hover:bg-blue-50/80 cursor-pointer flex items-center gap-2.5 transition text-slate-700 select-none ${esSeleccionada ? 'bg-blue-50/60 font-bold' : ''}" data-val="${escaparHtml(opc.value)}">
                                <div class="w-3.5 h-3.5 rounded-xs border ${esSeleccionada ? 'border-blue-600 bg-blue-600 text-white' : 'border-slate-400 bg-white'} flex items-center justify-center shrink-0 text-[10px] font-black transition">
                                    ${esSeleccionada ? '✓' : ''}
                                </div>
                                <span class="truncate text-xs ${esSeleccionada ? 'font-bold text-blue-900' : 'text-slate-800 font-medium'}" title="${escaparHtml(opc.label)}">${escaparHtml(opc.label)}</span>
                            </div>
                        `;
                    });
                }

                listaEl.innerHTML = html;

                // Eventos de clic en las opciones
                listaEl.querySelectorAll('.opcion-pbi').forEach(itemEl => {
                    itemEl.addEventListener('click', (e) => {
                        e.stopPropagation();
                        const val = itemEl.getAttribute('data-val');
                        if (esMultiple) {
                            toggleMultiple(val);
                        } else {
                            seleccionarSimple(val === "__TODAS__" ? "" : val);
                        }
                    });
                });
            }

            function toggleMultiple(val) {
                if (val === "__TODAS__") {
                    valoresSeleccionados.clear();
                } else {
                    if (valoresSeleccionados.has(val)) {
                        valoresSeleccionados.delete(val);
                    } else {
                        valoresSeleccionados.add(val);
                    }
                }
                actualizarTextoGatillo();
                renderizarOpciones();
                if (typeof onSelect === 'function') {
                    onSelect(Array.from(valoresSeleccionados));
                }
            }

            function seleccionarSimple(nuevoValor) {
                valorSeleccionado = nuevoValor;
                actualizarTextoGatillo();
                cerrar();
                if (typeof onSelect === 'function') {
                    onSelect(valorSeleccionado);
                }
            }

            function abrir() {
                // Cerrar cualquier otro menú abierto
                document.querySelectorAll('[id^="menu-dropdown-"]').forEach(m => {
                    if (m !== menu) m.classList.add('hidden');
                });
                document.querySelectorAll('[id^="btn-trigger-"]').forEach(b => {
                    if (b !== btnTrigger) b.setAttribute('aria-expanded', 'false');
                });
                document.querySelectorAll('[id^="arrow-trigger-"]').forEach(a => {
                    if (a !== arrow) a.classList.remove('rotate-180');
                });

                menu.classList.remove('hidden');
                btnTrigger.setAttribute('aria-expanded', 'true');
                if (arrow) arrow.classList.add('rotate-180');
                filtroQuery = "";
                inputBuscar.value = "";
                if (btnLimpiar) btnLimpiar.classList.add('hidden');
                renderizarOpciones();

                setTimeout(() => {
                    inputBuscar.focus();
                    const selEl = listaEl.querySelector('.bg-blue-50\\/60');
                    if (selEl) selEl.scrollIntoView({ block: 'nearest' });
                }, 40);
            }

            function cerrar() {
                menu.classList.add('hidden');
                btnTrigger.setAttribute('aria-expanded', 'false');
                if (arrow) arrow.classList.remove('rotate-180');
            }

            function alternar() {
                if (menu.classList.contains('hidden')) {
                    abrir();
                } else {
                    cerrar();
                }
            }

            // Eventos del Gatillo
            btnTrigger.addEventListener('click', (e) => {
                e.stopPropagation();
                alternar();
            });

            // Evitar que el clic dentro del menú lo cierre
            menu.addEventListener('click', (e) => {
                e.stopPropagation();
            });

            // Input Buscar
            inputBuscar.addEventListener('input', (e) => {
                filtroQuery = e.target.value;
                if (btnLimpiar) {
                    if (filtroQuery.trim()) {
                        btnLimpiar.classList.remove('hidden');
                    } else {
                        btnLimpiar.classList.add('hidden');
                    }
                }
                renderizarOpciones();
            });

            inputBuscar.addEventListener('keydown', (e) => {
                if (e.key === 'Enter') {
                    e.preventDefault();
                    const primeraOpcion = listaEl.querySelector('.opcion-pbi');
                    if (primeraOpcion) {
                        const val = primeraOpcion.getAttribute('data-val');
                        if (esMultiple) {
                            toggleMultiple(val);
                        } else {
                            seleccionarSimple(val === "__TODAS__" ? "" : val);
                        }
                    }
                } else if (e.key === 'Escape') {
                    cerrar();
                }
            });

            if (btnLimpiar) {
                btnLimpiar.addEventListener('click', (e) => {
                    e.stopPropagation();
                    inputBuscar.value = '';
                    filtroQuery = '';
                    btnLimpiar.classList.add('hidden');
                    renderizarOpciones();
                    inputBuscar.focus();
                });
            }

            // Cerrar al hacer clic fuera del componente
            document.addEventListener('click', (e) => {
                if (!contenedor.contains(e.target)) {
                    cerrar();
                }
            });

            actualizarTextoGatillo();

            return {
                setValor: (val) => {
                    if (esMultiple) {
                        valoresSeleccionados = new Set(Array.isArray(val) ? val : (val ? [val] : []));
                    } else {
                        valorSeleccionado = val;
                    }
                    actualizarTextoGatillo();
                    renderizarOpciones();
                },
                actualizarOpciones: (nuevasOpciones, nuevoValor = null) => {
                    opciones = nuevasOpciones || [];
                    if (nuevoValor !== null) {
                        if (esMultiple) {
                            valoresSeleccionados = new Set(Array.isArray(nuevoValor) ? nuevoValor : (nuevoValor ? [nuevoValor] : []));
                        } else {
                            valorSeleccionado = nuevoValor;
                        }
                    } else if (!esMultiple && !opciones.some(o => o.value === valorSeleccionado)) {
                        valorSeleccionado = opciones.length > 0 ? opciones[0].value : "";
                    }
                    filtroQuery = "";
                    if (inputBuscar) inputBuscar.value = "";
                    if (btnLimpiar) btnLimpiar.classList.add('hidden');
                    actualizarTextoGatillo();
                    renderizarOpciones();
                },
                getValor: () => esMultiple ? Array.from(valoresSeleccionados) : valorSeleccionado,
                getValores: () => Array.from(valoresSeleccionados),
                getQuery: () => filtroQuery,
                limpiar: () => {
                    if (esMultiple) valoresSeleccionados.clear();
                    else valorSeleccionado = "";
                    actualizarTextoGatillo();
                    renderizarOpciones();
                }
            };
        }
