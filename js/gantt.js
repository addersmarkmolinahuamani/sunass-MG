// =========================================================================
// MÓDULO GANTT: Línea de tiempo regulatoria y análisis de franja temporal
// =========================================================================

        // =========================================================================
        // LÓGICA DEL DIAGRAMA GANTT: LÍNEA DE TIEMPO REGULATORIA (TEMA CLARO CÁLIDO)
        // =========================================================================
        let datosGanttCache = null;
        let filtroQueryGantt = "";
        let mostrarFranjaFen = false;
        let aniosExpandidosGantt = new Set(); // Conjunto de años expandidos simultáneamente (ej: 2015, 2025, 2026)

        const NOMBRES_MESES_CORTOS_GANTT = ['Ene', 'Feb', 'Mar', 'Abr', 'May', 'Jun', 'Jul', 'Ago', 'Set', 'Oct', 'Nov', 'Dic'];

        function calcularEscalaGantt(aniosExpandidos = aniosExpandidosGantt, factorZoom = 8) {
            const posMonth = new Array(TOTAL_MESES_GANTT + 1);
            posMonth[0] = 0;
            const expSet = (aniosExpandidos instanceof Set) ? aniosExpandidos : new Set(aniosExpandidos ? [aniosExpandidos] : []);
            for (let m = 0; m < TOTAL_MESES_GANTT; m++) {
                const y = ANIO_INICIAL_GANTT + Math.floor(m / 12);
                const w = expSet.has(y) ? factorZoom : 1;
                posMonth[m + 1] = posMonth[m] + w;
            }
            const totalUnits = posMonth[TOTAL_MESES_GANTT];
            return {
                totalUnits,
                getLeftPct: (mIdx) => (posMonth[Math.max(0, Math.min(TOTAL_MESES_GANTT, mIdx))] / totalUnits) * 100,
                getWidthPct: (sM, eM) => {
                    const s = Math.max(0, Math.min(TOTAL_MESES_GANTT, sM));
                    const e = Math.max(0, Math.min(TOTAL_MESES_GANTT, eM));
                    return ((posMonth[e] - posMonth[s]) / totalUnits) * 100;
                },
                getYearPct: (y) => {
                    const mStart = (y - ANIO_INICIAL_GANTT) * 12;
                    const mEnd = mStart + 12;
                    return {
                        leftPct: (posMonth[mStart] / totalUnits) * 100,
                        widthPct: ((posMonth[mEnd] - posMonth[mStart]) / totalUnits) * 100
                    };
                }
            };
        }

        function toggleExpandirAnioGantt(anio) {
            const anioInt = parseInt(anio, 10);
            if (isNaN(anioInt)) return;

            const estabaExpandido = aniosExpandidosGantt.has(anioInt);
            if (estabaExpandido) {
                aniosExpandidosGantt.delete(anioInt);
            } else {
                aniosExpandidosGantt.add(anioInt);
            }

            renderizarDiagramaGantt();

            if (!estabaExpandido) {
                setTimeout(() => {
                    const elHeader = document.querySelector(`[data-gantt-anio="${anioInt}"]`);
                    const scrollArea = document.getElementById('contenedor-scroll-gantt');
                    if (elHeader && scrollArea) {
                        const rectHeader = elHeader.getBoundingClientRect();
                        const rectScroll = scrollArea.getBoundingClientRect();
                        const targetScrollLeft = scrollArea.scrollLeft + rectHeader.left - rectScroll.left - 290;
                        scrollArea.scrollTo({ left: Math.max(0, targetScrollLeft), behavior: 'smooth' });
                    }
                }, 40);
            }
        }

        const COLORES_PERIODOS_GANTT = {
            'I PR': {
                bg: 'bg-[#1d4ed8]',
                border: 'border-[#1e40af]',
                text: 'text-white',
                hex: '#1d4ed8'
            },
            'II PR': {
                bg: 'bg-[#047857]',
                border: 'border-[#065f46]',
                text: 'text-white',
                hex: '#047857'
            },
            'III PR': {
                bg: 'bg-[#6d28d9]',
                border: 'border-[#5b21b6]',
                text: 'text-white',
                hex: '#6d28d9'
            },
            'IV PR': {
                bg: 'bg-[#b45309]',
                border: 'border-[#92400e]',
                text: 'text-white',
                hex: '#b45309'
            },
            'V PR': {
                bg: 'bg-[#be123c]',
                border: 'border-[#9f1239]',
                text: 'text-white',
                hex: '#be123c'
            }
        };

        const ANIO_INICIAL_GANTT = 2006;
        const ANIO_FINAL_GANTT = 2029;
        const TOTAL_ANIOS_GANTT = ANIO_FINAL_GANTT - ANIO_INICIAL_GANTT + 1; // 24 años (2006 al 2029)
        const TOTAL_MESES_GANTT = TOTAL_ANIOS_GANTT * 12; // 288 meses

        const MESES_INDICE_GANTT = {
            'ene': 0, 'feb': 1, 'mar': 2, 'abr': 3, 'may': 4, 'jun': 5,
            'jul': 6, 'ago': 7, 'set': 8, 'sep': 8, 'oct': 9, 'nov': 10, 'dic': 11
        };

        function parsearInicioFinMes(rango) {
            if (!rango || typeof rango !== 'string') return null;
            const parts = rango.split('-');
            if (parts.length >= 2) {
                const sPart = parts[0].trim().toLowerCase();
                const ePart = parts[1].trim().toLowerCase();
                let mS = null, mE = null;
                for (let m in MESES_INDICE_GANTT) {
                    if (sPart.includes(m) && mS === null) mS = MESES_INDICE_GANTT[m];
                    if (ePart.includes(m) && mE === null) mE = MESES_INDICE_GANTT[m];
                }
                const nS = sPart.match(/\d{2,4}/g);
                const nE = ePart.match(/\d{2,4}/g);
                if (nS && nE && mS !== null && mE !== null) {
                    const yS = parseInt(nS[0].length === 2 ? '20' + nS[0] : nS[0], 10);
                    const yE = parseInt(nE[0].length === 2 ? '20' + nE[0] : nE[0], 10);
                    return { yS, mS, yE, mE };
                }
            }
            return null;
        }

        function prepararDatosGantt() {
            if (datosGanttCache && datosGanttCache.length > 0) return datosGanttCache;

            if (typeof db_informes === 'undefined' || !db_informes.length) {
                if (typeof matrizInformesNacional !== 'undefined' && matrizInformesNacional.length) {
                    db_informes = matrizInformesNacional;
                }
            }

            const fuente = (typeof db_informes !== 'undefined' && db_informes.length) 
                ? db_informes 
                : ((typeof matrizInformesNacional !== 'undefined') ? matrizInformesNacional : []);

            const ordPer = { 'I PR': 1, 'II PR': 2, 'III PR': 3, 'IV PR': 4, 'V PR': 5 };
            const ordAnio = (a) => {
                if (typeof a !== 'string') return 99;
                if (a.startsWith('Año ')) {
                    const n = parseInt(a.replace(/\D/g, ''), 10);
                    return isNaN(n) ? 99 : n;
                }
                if (a.startsWith('PT ')) {
                    const n = parseInt(a.replace(/\D/g, ''), 10);
                    return isNaN(n) ? 99 : 10 + n;
                }
                return 99;
            };

            // Excluir Año Base, Acumulado y filas 'AS N' duplicadas dentro de Agua y Saneamiento
            // (los años de Aguas Subterráneas ya existen como registros propios con Tipo_Servicio = 'Aguas Subterráneas')
            const fuenteFiltrada = fuente.filter(item => {
                const anio = String(item.Año_Regulatorio || '').trim();
                if (!anio || anio === 'Año Base' || anio === 'Acumulado' || /^AS\s*\d+/i.test(anio)) return false;
                return true;
            });

            const serviciosPorCod = new Map();
            const nombrePrincipalPorCod = new Map();
            const mapFilas = new Map();

            fuenteFiltrada.forEach(item => {
                const rawCod = String(item.Cod_EP || '').trim();
                if (!rawCod) return;

                const codPadded = normalizarCodigoEps(rawCod);
                const servNorm = normalizarTipoServicioDoc(item.Tipo_Servicio);
                let nombre = String(item.Nombre_EPS || '').trim();
                if (codPadded === '008') nombre = 'UE AGUA TUMBES';
                const numCod = parseInt(codPadded, 10);

                if (!serviciosPorCod.has(codPadded)) serviciosPorCod.set(codPadded, new Set());
                serviciosPorCod.get(codPadded).add(servNorm);

                if (servNorm === 'Agua y Saneamiento' || !nombrePrincipalPorCod.has(codPadded)) {
                    if (nombre) nombrePrincipalPorCod.set(codPadded, nombre);
                }

                const rowKey = `${codPadded}|||${servNorm}`;
                if (!mapFilas.has(rowKey)) {
                    mapFilas.set(rowKey, {
                        rowKey: rowKey,
                        cod: codPadded,
                        num: isNaN(numCod) ? 9999 : numCod,
                        nombre: nombrePrincipalPorCod.get(codPadded) || nombre,
                        tipoServicio: servNorm,
                        esMultiServicio: false,
                        rawItems: []
                    });
                }

                mapFilas.get(rowKey).rawItems.push(item);
            });

            const mapQ = (typeof MAPA_QUINQUENIOS !== 'undefined') ? MAPA_QUINQUENIOS : {};
            const mapR = (typeof MAPA_RANGOS_ANIOS !== 'undefined') ? MAPA_RANGOS_ANIOS : {};

            const ordServicio = { 'Agua y Saneamiento': 0, 'Aguas Subterráneas': 1 };
            const listaEps = Array.from(mapFilas.values()).sort((a, b) => {
                if (a.num !== b.num) return a.num - b.num;
                return (ordServicio[a.tipoServicio] ?? 9) - (ordServicio[b.tipoServicio] ?? 9);
            });

            listaEps.forEach(eps => {
                eps.nombre = nombrePrincipalPorCod.get(eps.cod) || eps.nombre;
                eps.esMultiServicio = (serviciosPorCod.get(eps.cod)?.size || 1) > 1;

                // Agrupar por Periodo Regulatorio
                const porPeriodo = {};
                eps.rawItems.forEach(it => {
                    const pr = it.Periodo_Regulatorio || 'I PR';
                    if (!porPeriodo[pr]) porPeriodo[pr] = [];
                    porPeriodo[pr].push(it);
                });

                const aniosResueltos = [];
                const periodosOrdenados = Object.keys(porPeriodo).sort((x, y) => (ordPer[x] || 99) - (ordPer[y] || 99));

                periodosOrdenados.forEach(pr => {
                    const itemsPr = porPeriodo[pr];
                    // Eliminar duplicados si existieran
                    const seen = new Set();
                    const itemsUnicos = [];
                    itemsPr.forEach(it => {
                        const anio = it.Año_Regulatorio;
                        if (!seen.has(anio)) {
                            seen.add(anio);
                            itemsUnicos.push(it);
                        }
                    });
                    itemsUnicos.sort((x, y) => ordAnio(x.Año_Regulatorio) - ordAnio(y.Año_Regulatorio));

                    // Determinar fecha base del periodo (año y mes)
                    let baseYear = null;
                    let baseMonth = 0; // Por defecto enero

                    for (let idx = 0; idx < itemsUnicos.length; idx++) {
                        const it = itemsUnicos[idx];
                        const claveR = `${eps.cod}_${pr}_${it.Año_Regulatorio}`;
                        const rangoTexto = it.Rango_Anio || mapR[claveR] || '';
                        const parsed = parsearInicioFinMes(rangoTexto);
                        if (parsed && (parsed.yE - parsed.yS) <= 1) {
                            baseYear = parsed.yS - idx;
                            baseMonth = parsed.mS;
                            break;
                        }
                    }

                    // Si no se dedujo de Rango_Anio, buscar en Quinquenio oficial
                    if (baseYear === null) {
                        const claveQ = `${eps.cod}_${pr}`;
                        const qm = String(itemsUnicos[0].Quinquenio || mapQ[claveQ] || '').match(/\d{4}/);
                        if (qm) {
                            baseYear = parseInt(qm[0], 10);
                            baseMonth = 0;
                        } else {
                            baseYear = 2015;
                            baseMonth = 0;
                        }
                    }

                    itemsUnicos.forEach((it, idx) => {
                        let yStart = baseYear + idx;
                        let mStart = baseMonth;

                        const claveR = `${eps.cod}_${pr}_${it.Año_Regulatorio}`;
                        const rangoTexto = it.Rango_Anio || mapR[claveR] || '';
                        const parsed = parsearInicioFinMes(rangoTexto);
                        if (parsed && (parsed.yE - parsed.yS) <= 1) {
                            yStart = parsed.yS;
                            mStart = parsed.mS;
                        }

                        // Calcular posición porcentual exacta en la línea de tiempo continua (288 meses = 100%)
                        const startMonthIndex = (yStart - ANIO_INICIAL_GANTT) * 12 + mStart;
                        const leftPct = Math.max(0, (startMonthIndex / TOTAL_MESES_GANTT) * 100);
                        // Ancho de 1 año regulatorio exacto (12 meses en una escala de 288 meses): (12 / 288) * 100 = 4.16667%
                        const widthPct = (12 / TOTAL_MESES_GANTT) * 100;

                        aniosResueltos.push({
                            periodo: pr,
                            anio: it.Año_Regulatorio,
                            calYear: yStart,
                            calMonth: mStart,
                            startMonthIndex: startMonthIndex,
                            endMonthIndex: startMonthIndex + 12,
                            leftPct: leftPct,
                            widthPct: widthPct,
                            estado: it.Estado_Evaluacion || null,
                            rango: rangoTexto,
                            quinquenio: it.Quinquenio || mapQ[`${eps.cod}_${pr}`] || '',
                            infFisc: it.Inf_Fiscalizacion || it.Inf_Fisc_Final || it.Inf_Fisc_Inicial || null,
                            infPas: it.Inf_PAS_Decision || it.Inf_PAS_Instruccion || null
                        });
                    });
                });

                eps.anios = aniosResueltos;
            });

            if (listaEps && listaEps.length > 0) {
                datosGanttCache = listaEps;
            }
            return listaEps;
        }

        function abrirModalGantt() {
            cambiarModulo('gantt');
        }

        function cerrarModalGantt() {
            cambiarModulo('tablero');
        }

        function inicializarFiltrosGantt() {
            if (dropdownEpsGanttInstance) return;
            const listaEps = prepararDatosGantt();
            if (!listaEps || !listaEps.length) return;

            const epsMapGantt = new Map();
            listaEps.forEach(item => {
                const cod = String(item.cod || '').padStart(3, '0');
                if (!epsMapGantt.has(cod)) {
                    epsMapGantt.set(cod, {
                        value: cod,
                        label: `${cod}. ${item.nombre}`,
                        searchText: `${cod} ${item.nombre}`
                    });
                }
            });
            const opcionesGanttEps = Array.from(epsMapGantt.values()).sort((a, b) => parseInt(a.value, 10) - parseInt(b.value, 10));

            dropdownEpsGanttInstance = crearDropdownPowerBI({
                idContenedor: 'contenedor-filtro-eps-gantt',
                idTrigger: 'btn-trigger-eps-gantt',
                idLabel: 'lbl-trigger-eps-gantt',
                idArrow: 'arrow-trigger-eps-gantt',
                idMenu: 'menu-dropdown-eps-gantt',
                idInput: 'input-buscar-eps-gantt',
                idBtnLimpiar: 'btn-limpiar-eps-gantt',
                idLista: 'lista-opciones-eps-gantt',
                opciones: opcionesGanttEps,
                esMultiple: true,
                permitirTodas: true,
                textoTodas: "Todas",
                valorInicial: [],
                onSelect: () => {
                    renderizarDiagramaGantt();
                }
            });

            // Poblar selectores de año de franja temporal
            const selAnioIni = document.getElementById('franja-anio-inicio');
            const selAnioFin = document.getElementById('franja-anio-fin');
            if (selAnioIni && selAnioFin) {
                let opts = '';
                for (let y = ANIO_INICIAL_GANTT; y <= ANIO_FINAL_GANTT; y++) {
                    opts += `<option value="${y}">${y}</option>`;
                }
                selAnioIni.innerHTML = opts;
                selAnioFin.innerHTML = opts;
                selAnioIni.value = String(configFranjaGantt.anioInicio);
                selAnioFin.value = String(configFranjaGantt.anioFin);
            }
            const selMesIni = document.getElementById('franja-mes-inicio');
            const selMesFin = document.getElementById('franja-mes-fin');
            if (selMesIni) selMesIni.value = String(configFranjaGantt.mesInicio);
            if (selMesFin) selMesFin.value = String(configFranjaGantt.mesFin);

            const chkFenLateral = document.getElementById('chk-preset-fen-lateral');
            if (chkFenLateral) {
                const esFen = (configFranjaGantt.anioInicio === 2026 && configFranjaGantt.mesInicio === 11 && configFranjaGantt.anioFin === 2027 && configFranjaGantt.mesFin === 4 && configFranjaGantt.activa);
                chkFenLateral.checked = esFen;
            }
        }

        const NOMBRES_MESES_COMPLETOS = ['Enero', 'Febrero', 'Marzo', 'Abril', 'Mayo', 'Junio', 'Julio', 'Agosto', 'Setiembre', 'Octubre', 'Noviembre', 'Diciembre'];
        
        let configFranjaGantt = {
            activa: true,
            mesInicio: 11, // Noviembre
            anioInicio: 2026,
            mesFin: 4,    // Abril
            anioFin: 2027,
            nombre: 'FEN (Nov 2026 - Abr 2027)'
        };
        let filtroCategoriaFranja = null; // 'primer_anio' | 'penultimo_anio' | 'ultimo_anio' | 'transicion' | null

        function getMesIndexInicioFranja() {
            return (configFranjaGantt.anioInicio - ANIO_INICIAL_GANTT) * 12 + (configFranjaGantt.mesInicio - 1);
        }

        function getMesIndexFinFranja() {
            return (configFranjaGantt.anioFin - ANIO_INICIAL_GANTT) * 12 + configFranjaGantt.mesFin;
        }

        function toggleFranjaActiva(activa) {
            configFranjaGantt.activa = Boolean(activa);
            mostrarFranjaFen = configFranjaGantt.activa;
            
            const chkSide = document.getElementById('franja-activa-toggle');
            if (chkSide) chkSide.checked = configFranjaGantt.activa;

            const esFen = (configFranjaGantt.anioInicio === 2026 && configFranjaGantt.mesInicio === 11 && configFranjaGantt.anioFin === 2027 && configFranjaGantt.mesFin === 4);
            const lblEstado = document.getElementById('lbl-estado-franja');
            if (lblEstado) {
                lblEstado.textContent = configFranjaGantt.activa ? (esFen ? 'Activa (FEN)' : 'Activa') : 'Inactiva';
            }

            renderizarDiagramaGantt();
        }

        function togglePresetFenLateral(checked) {
            if (checked) {
                // Al marcar FEN, carga los valores de FEN sin alterar el estado activo/inactivo de la franja
                configFranjaGantt.mesInicio = 11;
                configFranjaGantt.anioInicio = 2026;
                configFranjaGantt.mesFin = 4;
                configFranjaGantt.anioFin = 2027;
                configFranjaGantt.nombre = 'FEN (Nov 2026 - Abr 2027)';

                const mI = document.getElementById('franja-mes-inicio');
                if (mI) mI.value = 11;
                const aI = document.getElementById('franja-anio-inicio');
                if (aI) aI.value = 2026;
                const mF = document.getElementById('franja-mes-fin');
                if (mF) mF.value = 4;
                const aF = document.getElementById('franja-anio-fin');
                if (aF) aF.value = 2027;
            } else {
                // Al desmarcar FEN, NO se apaga la franja: permanece activa o inactiva según su switch
                configFranjaGantt.nombre = `Franja (${NOMBRES_MESES_CORTOS_GANTT[configFranjaGantt.mesInicio-1]} ${configFranjaGantt.anioInicio} - ${NOMBRES_MESES_CORTOS_GANTT[configFranjaGantt.mesFin-1]} ${configFranjaGantt.anioFin})`;
            }

            const chkFenLateral = document.getElementById('chk-preset-fen-lateral');
            if (chkFenLateral) chkFenLateral.checked = Boolean(checked);

            const esFen = (configFranjaGantt.anioInicio === 2026 && configFranjaGantt.mesInicio === 11 && configFranjaGantt.anioFin === 2027 && configFranjaGantt.mesFin === 4 && checked);
            const lblEstado = document.getElementById('lbl-estado-franja');
            if (lblEstado) {
                lblEstado.textContent = configFranjaGantt.activa ? (esFen ? 'Activa (FEN)' : 'Activa') : 'Inactiva';
            }

            renderizarDiagramaGantt();
        }

        function toggleFranjaFen(activado) {
            toggleFranjaActiva(activado);
        }

        function cambiarFiltroFenGantt(val) {
            toggleFranjaActiva(val === 'true');
        }

        function aplicarPresetFen() {
            togglePresetFenLateral(true);
        }

        function actualizarFranjaPersonalizada() {
            const mI = parseInt(document.getElementById('franja-mes-inicio')?.value || '11', 10);
            const aI = parseInt(document.getElementById('franja-anio-inicio')?.value || '2026', 10);
            const mF = parseInt(document.getElementById('franja-mes-fin')?.value || '4', 10);
            const aF = parseInt(document.getElementById('franja-anio-fin')?.value || '2027', 10);

            // Actualizar rango temporal sin alterar el switch activo/inactivo
            configFranjaGantt.mesInicio = mI;
            configFranjaGantt.anioInicio = aI;
            configFranjaGantt.mesFin = mF;
            configFranjaGantt.anioFin = aF;

            const esFen = (aI === 2026 && mI === 11 && aF === 2027 && mF === 4);
            configFranjaGantt.nombre = esFen ? 'FEN (Nov 2026 - Abr 2027)' : `Franja (${NOMBRES_MESES_CORTOS_GANTT[mI-1]} ${aI} - ${NOMBRES_MESES_CORTOS_GANTT[mF-1]} ${aF})`;

            // Sincronizar el checkbox FEN según el rango seleccionado
            const chkFenLateral = document.getElementById('chk-preset-fen-lateral');
            if (chkFenLateral) chkFenLateral.checked = esFen;

            const lblEstado = document.getElementById('lbl-estado-franja');
            if (lblEstado) {
                lblEstado.textContent = configFranjaGantt.activa ? (esFen ? 'Activa (FEN)' : 'Activa') : 'Inactiva';
            }

            renderizarDiagramaGantt();
        }

        function analizarFranjaTemporal(mStart, mEnd, listaEps) {
            const res = {
                primerAnio: new Map(),
                penultimoAnio: new Map(),
                ultimoAnio: new Map(),
                transicion: new Map(),
                primerAnioRows: new Set(),
                penultimoAnioRows: new Set(),
                ultimoAnioRows: new Set(),
                transicionRows: new Set()
            };

            const fuente = (listaEps && listaEps.length) ? listaEps : prepararDatosGantt();
            fuente.forEach(eps => {
                const aniosPeriodo = {};
                eps.anios.forEach(a => {
                    if (!aniosPeriodo[a.periodo]) aniosPeriodo[a.periodo] = [];
                    aniosPeriodo[a.periodo].push(a);
                });

                eps.anios.forEach(a => {
                    const solapa = Math.max(a.startMonthIndex, mStart) < Math.min(a.endMonthIndex, mEnd);
                    if (!solapa) return;

                    const anioStr = a.anio;
                    const itemsDelPeriodo = aniosPeriodo[a.periodo] || [];
                    const regularItems = itemsDelPeriodo.filter(x => !x.anio.startsWith('PT'));
                    const maxRegularIdx = regularItems.length - 1;
                    const regularIdx = regularItems.findIndex(x => x.anio === a.anio);
                    const rowId = eps.rowKey || `${eps.cod}|||${eps.tipoServicio || 'Agua y Saneamiento'}`;

                    if (anioStr.startsWith('PT')) {
                        res.transicion.set(eps.cod, { cod: eps.cod, nombre: eps.nombre, anio: a.anio, periodo: a.periodo, rango: a.rango });
                        res.transicionRows.add(rowId);
                    }

                    if (regularIdx === 0 || anioStr === 'Año 1') {
                        res.primerAnio.set(eps.cod, { cod: eps.cod, nombre: eps.nombre, anio: a.anio, periodo: a.periodo, rango: a.rango });
                        res.primerAnioRows.add(rowId);
                    }

                    if ((regularIdx > 0 && regularIdx === maxRegularIdx - 1) || (maxRegularIdx < 0 && anioStr === 'Año 4')) {
                        res.penultimoAnio.set(eps.cod, { cod: eps.cod, nombre: eps.nombre, anio: a.anio, periodo: a.periodo, rango: a.rango });
                        res.penultimoAnioRows.add(rowId);
                    }

                    if ((regularIdx > 0 && regularIdx === maxRegularIdx) || (maxRegularIdx < 0 && (anioStr === 'Año 5' || anioStr === 'Año 6'))) {
                        res.ultimoAnio.set(eps.cod, { cod: eps.cod, nombre: eps.nombre, anio: a.anio, periodo: a.periodo, rango: a.rango });
                        res.ultimoAnioRows.add(rowId);
                    }
                });
            });

            return res;
        }

        function filtrarPorCategoriaFranja(categoria) {
            if (filtroCategoriaFranja === categoria) {
                filtroCategoriaFranja = null;
            } else {
                filtroCategoriaFranja = categoria;
            }
            renderizarDiagramaGantt();
        }

        function expandirTodosLosAniosGantt() {
            for (let y = ANIO_MIN_GANTT; y <= ANIO_MAX_GANTT; y++) {
                aniosExpandidosGantt.add(y);
            }
            renderizarDiagramaGantt();
        }

        function contraerTodosLosAniosGantt() {
            aniosExpandidosGantt.clear();
            renderizarDiagramaGantt();
        }

        function limpiarFiltrosGantt() {
            if (dropdownEpsGanttInstance) dropdownEpsGanttInstance.limpiar();
            filtroCategoriaFranja = null;
            aplicarPresetFen();
            contraerTodosLosAniosGantt();
        }

        function filtrarGanttPorEps(query) {
            filtroQueryGantt = (query || '').toLowerCase().trim();
            renderizarDiagramaGantt();
        }

        function renderizarDiagramaGantt() {
            const headerEl = document.getElementById('gantt-header-eje-x');
            const cuerpoEl = document.getElementById('gantt-cuerpo-filas');
            const contadorEl = document.getElementById('gantt-contador-eps');
            if (!cuerpoEl) return;

            const listaEps = prepararDatosGantt();
            const escala = calcularEscalaGantt(aniosExpandidosGantt, 8);

            // Ajustar ancho mínimo del contenedor según la cantidad de años expandidos simultáneamente
            const numExp = aniosExpandidosGantt.size;
            const extraWidth = numExp * 480;
            const minTotalWidth = 1440 + extraWidth;
            const minTrackWidth = 1152 + extraWidth;

            const wrapperInner = document.querySelector('#contenedor-scroll-gantt > div');
            if (wrapperInner) {
                wrapperInner.style.minWidth = minTotalWidth + 'px';
            }

            // Actualizar badge/botón de zoom en la barra superior
            const badgeZoom = document.getElementById('badge-zoom-gantt');
            if (badgeZoom) {
                if (numExp > 0) {
                    badgeZoom.className = "flex items-center gap-1.5 px-2.5 py-1 bg-amber-50 border border-amber-300 rounded-lg text-amber-950 shadow-sm select-none";
                    badgeZoom.innerHTML = `
                        <span class="text-xs">📅</span>
                        <span class="text-[11px] font-bold">${numExp} año${numExp > 1 ? 's' : ''} desplegado${numExp > 1 ? 's' : ''}</span>
                        <button onclick="contraerTodosLosAniosGantt()" class="ml-1 px-1.5 py-0.5 bg-white hover:bg-red-50 text-red-700 hover:text-red-900 border border-amber-300 rounded text-[10px] font-black transition shadow-sm">
                            ▲ Contraer todo${numExp > 1 ? 's' : ''}
                        </button>
                    `;
                } else {
                    badgeZoom.className = "hidden lg:flex items-center gap-1.5 px-2.5 py-1 bg-sky-50/90 border border-sky-300 rounded-lg text-sky-900 shadow-sm select-none";
                    badgeZoom.innerHTML = `
                        <span class="text-xs">📅</span>
                        <span class="text-[11px] font-bold">Clic en los años para ver mes a mes</span>
                    `;
                }
            }

            // Calcular análisis de franja temporal y actualizar tarjetas
            let mStartFranja = 0;
            let mEndFranja = 0;
            let analisisFranja = {
                primerAnio: new Map(),
                penultimoAnio: new Map(),
                ultimoAnio: new Map(),
                transicion: new Map(),
                primerAnioRows: new Set(),
                penultimoAnioRows: new Set(),
                ultimoAnioRows: new Set(),
                transicionRows: new Set()
            };

            if (configFranjaGantt.activa) {
                mStartFranja = getMesIndexInicioFranja();
                mEndFranja = getMesIndexFinFranja();
                if (mEndFranja <= mStartFranja) mEndFranja = mStartFranja + 1;
                analisisFranja = analizarFranjaTemporal(mStartFranja, mEndFranja, listaEps);
            }

            // Actualizar valores de las 4 Tarjetas de Análisis
            const kpiP1 = document.getElementById('kpi-franja-primer-anio');
            const kpiP4 = document.getElementById('kpi-franja-penultimo-anio');
            const kpiP5 = document.getElementById('kpi-franja-ultimo-anio');
            const kpiPT = document.getElementById('kpi-franja-transicion');

            if (kpiP1) kpiP1.textContent = configFranjaGantt.activa ? analisisFranja.primerAnio.size : '—';
            if (kpiP4) kpiP4.textContent = configFranjaGantt.activa ? analisisFranja.penultimoAnio.size : '—';
            if (kpiP5) kpiP5.textContent = configFranjaGantt.activa ? analisisFranja.ultimoAnio.size : '—';
            if (kpiPT) kpiPT.textContent = configFranjaGantt.activa ? analisisFranja.transicion.size : '—';

            // Resaltar tarjeta activa si hay filtro por categoría
            const mapCards = {
                'primer_anio': document.getElementById('card-franja-primer-anio'),
                'penultimo_anio': document.getElementById('card-franja-penultimo-anio'),
                'ultimo_anio': document.getElementById('card-franja-ultimo-anio'),
                'transicion': document.getElementById('card-franja-transicion')
            };
            Object.keys(mapCards).forEach(k => {
                const c = mapCards[k];
                if (!c) return;
                if (filtroCategoriaFranja === k && configFranjaGantt.activa) {
                    c.className = "bg-blue-50/90 p-3 rounded-xl border-2 border-blue-600 shadow-md flex items-center justify-between gap-2 cursor-pointer transition";
                } else {
                    c.className = "bg-white p-3 rounded-xl border border-slate-200 shadow-sm flex items-center justify-between gap-2 cursor-pointer hover:border-blue-400 hover:shadow-sm transition";
                }
            });

            // Actualizar etiqueta en cabecera
            const lblTopFranja = document.getElementById('lbl-franja-top-texto');
            if (lblTopFranja) {
                const esFen = (configFranjaGantt.anioInicio === 2026 && configFranjaGantt.mesInicio === 11 && configFranjaGantt.anioFin === 2027 && configFranjaGantt.mesFin === 4);
                lblTopFranja.textContent = esFen 
                    ? 'Franja FEN (Nov 26 - Abr 27)' 
                    : `Franja (${NOMBRES_MESES_CORTOS_GANTT[configFranjaGantt.mesInicio-1]} ${configFranjaGantt.anioInicio} - ${NOMBRES_MESES_CORTOS_GANTT[configFranjaGantt.mesFin-1]} ${configFranjaGantt.anioFin})`;
            }

            // 1. Filtrar filas (EPS / Servicio) según Dropdown PowerBI, categoría de franja y búsqueda
            const epsSeleccionadas = dropdownEpsGanttInstance ? dropdownEpsGanttInstance.getValores() : [];
            const codigosSeleccionadosSet = new Set(epsSeleccionadas.map(c => String(c).padStart(3, '0')));

            const epsFiltradas = listaEps.filter(eps => {
                if (codigosSeleccionadosSet.size > 0 && !codigosSeleccionadosSet.has(eps.cod)) {
                    return false;
                }
                if (filtroQueryGantt) {
                    const texto = `${eps.cod} ${eps.nombre} ${eps.tipoServicio || ''}`.toLowerCase();
                    if (!texto.includes(filtroQueryGantt)) return false;
                }
                if (filtroCategoriaFranja && configFranjaGantt.activa) {
                    const rk = eps.rowKey || `${eps.cod}|||${eps.tipoServicio || 'Agua y Saneamiento'}`;
                    if (filtroCategoriaFranja === 'primer_anio' && !analisisFranja.primerAnioRows.has(rk)) return false;
                    if (filtroCategoriaFranja === 'penultimo_anio' && !analisisFranja.penultimoAnioRows.has(rk)) return false;
                    if (filtroCategoriaFranja === 'ultimo_anio' && !analisisFranja.ultimoAnioRows.has(rk)) return false;
                    if (filtroCategoriaFranja === 'transicion' && !analisisFranja.transicionRows.has(rk)) return false;
                }
                return true;
            });

            const totalUniqueEps = new Set(listaEps.map(e => e.cod)).size;
            const filteredUniqueEps = new Set(epsFiltradas.map(e => e.cod)).size;

            if (contadorEl) {
                contadorEl.textContent = `${filteredUniqueEps}`;
            }
            const kpiSidebarGantt = document.getElementById('kpi-sidebar-gantt');
            if (kpiSidebarGantt) {
                kpiSidebarGantt.textContent = (epsFiltradas.length !== filteredUniqueEps)
                    ? `Mostrando ${filteredUniqueEps} de ${totalUniqueEps} EPS (${epsFiltradas.length} filas)`
                    : `Mostrando ${filteredUniqueEps} de ${totalUniqueEps} EPS`;
            }

            // 2. Renderizar encabezado Eje X (Años Calendario 2006 al 2029 con soporte interactivo de expansión múltiple)
            if (headerEl) {
                headerEl.className = `sticky top-0 z-30 flex items-stretch bg-[#eaeaea] border-b-2 border-stone-300 select-none shadow-sm ${numExp > 0 ? 'h-12' : 'h-10'}`;
                let htmlHeader = `
                    <div class="w-72 shrink-0 font-black text-xs text-[#002b66] tracking-wider uppercase flex items-center justify-between pl-4 pr-4 select-none sticky left-0 z-30 bg-[#eaeaea] h-full border-r-2 border-stone-300 shadow-[3px_0_6px_-2px_rgba(0,0,0,0.12)]">
                        <span>Empresa Prestadora</span>
                        <span id="gantt-contador-eps" class="text-[10px] text-blue-700 font-black bg-blue-100 px-2 py-0.5 rounded border border-blue-200 shadow-sm" title="${filteredUniqueEps} Empresas Prestadoras (${epsFiltradas.length} filas)">${filteredUniqueEps}</span>
                    </div>
                    <div style="min-width: ${minTrackWidth}px;" class="flex-1 relative flex items-center text-center font-black text-[11px] text-slate-700 h-full">
                `;
                for (let y = ANIO_INICIAL_GANTT; y <= ANIO_FINAL_GANTT; y++) {
                    const yPct = escala.getYearPct(y);
                    const estaExpandido = aniosExpandidosGantt.has(y);

                    if (estaExpandido) {
                        // Año Expandido: Cabecera con botón de contraer y 12 subcolumnas de meses
                        htmlHeader += `
                            <div data-gantt-anio="${y}" style="width: ${yPct.widthPct}%;" class="h-full px-0.5 flex flex-col justify-between select-none">
                                <div onclick="toggleExpandirAnioGantt(${y})" 
                                     class="w-full py-0.5 px-2 bg-amber-200/90 hover:bg-amber-300 text-amber-950 border border-amber-400 rounded-t flex items-center justify-between cursor-pointer transition shadow-sm" 
                                     title="Clic para contraer año ${y}">
                                    <span class="text-[11px] font-black flex items-center gap-1.5">
                                        <span>📅 ${y}</span>
                                        <span class="text-[9px] font-bold text-amber-900 bg-amber-100 px-1 py-0.2 rounded border border-amber-300">Mes a Mes</span>
                                    </span>
                                    <span class="text-[9.5px] font-black text-amber-900 hover:text-red-800 transition">▲ Contraer</span>
                                </div>
                                <div class="flex h-5 w-full items-center bg-white border-x border-b border-amber-300 rounded-b divide-x divide-amber-200/80 text-[9px] font-black text-amber-950 shadow-sm">
                        `;
                        for (let m = 0; m < 12; m++) {
                            htmlHeader += `
                                <div class="flex-1 h-full flex items-center justify-center hover:bg-amber-50" title="${NOMBRES_MESES_CORTOS_GANTT[m]} ${y}">
                                    ${NOMBRES_MESES_CORTOS_GANTT[m]}
                                </div>
                            `;
                        }
                        htmlHeader += `
                                </div>
                            </div>
                        `;
                    } else {
                        // Año Normal: Clickeable para expandir mes a mes (Centrado, sin lupita y estilo limpio uniforme)
                        htmlHeader += `
                            <div data-gantt-anio="${y}" style="width: ${yPct.widthPct}%;" class="h-full px-0.5 flex items-center select-none">
                                <div onclick="toggleExpandirAnioGantt(${y})" 
                                     class="w-full h-7 rounded border border-stone-200 bg-white text-slate-700 font-bold text-[11px] cursor-pointer transition flex items-center justify-center hover:border-blue-500 hover:bg-blue-50/80 hover:text-blue-900 shadow-sm select-none" 
                                     title="Año Calendario ${y} - Clic para ver mes a mes (Ene - Dic)">
                                    <span>${y}</span>
                                </div>
                            </div>
                        `;
                    }
                }
                if (configFranjaGantt.activa) {
                    const fLeft = escala.getLeftPct(mStartFranja);
                    const fWidth = escala.getWidthPct(mStartFranja, mEndFranja);
                    const esFen = (configFranjaGantt.anioInicio === 2026 && configFranjaGantt.mesInicio === 11 && configFranjaGantt.anioFin === 2027 && configFranjaGantt.mesFin === 4);
                    const tituloOverlay = esFen 
                        ? 'Franja de Emergencia: Fenómeno de El Niño (Noviembre 2026 a Abril 2027)' 
                        : `Franja Temporal (${NOMBRES_MESES_COMPLETOS[configFranjaGantt.mesInicio-1]} ${configFranjaGantt.anioInicio} a ${NOMBRES_MESES_COMPLETOS[configFranjaGantt.mesFin-1]} ${configFranjaGantt.anioFin})`;
                    htmlHeader += `
                        <div class="franja-fen-header absolute top-0 bottom-0 z-20 shadow-sm pointer-events-none" 
                             style="left: ${fLeft}%; width: ${fWidth}%;" 
                             title="${tituloOverlay}">
                        </div>
                    `;
                }
                htmlHeader += `</div>`;
                headerEl.innerHTML = htmlHeader;
            }

            if (epsFiltradas.length === 0) {
                cuerpoEl.innerHTML = `
                    <div class="p-8 text-center text-slate-500 text-xs italic bg-stone-50">
                        No se encontraron Empresas Prestadoras que coincidan con "${escaparHtml(filtroQueryGantt)}".
                    </div>
                `;
                return;
            }

            // 3. Renderizar filas de cada EPS en la cuadrícula temporal
            let htmlCuerpo = '';

            epsFiltradas.forEach((eps, epsIdx) => {
                const bgFila = (epsIdx % 2 === 0) ? 'bg-white' : 'bg-[#fafaf8]';
                const rowHeightClass = eps.esMultiServicio ? 'h-11' : 'h-9';
                const badgeServ = eps.esMultiServicio
                    ? (eps.tipoServicio === 'Aguas Subterráneas'
                        ? `<span class="inline-block w-fit px-1.5 py-0.2 rounded bg-teal-50 text-teal-800 border border-teal-300 text-[9px] font-bold leading-tight">Aguas Subterráneas</span>`
                        : `<span class="inline-block w-fit px-1.5 py-0.2 rounded bg-sky-50 text-sky-800 border border-sky-200 text-[9px] font-bold leading-tight">Agua y Saneamiento</span>`)
                    : '';
                const labelEpsHtml = eps.esMultiServicio
                    ? `<div class="flex flex-col justify-center min-w-0 gap-0.5">
                           <span class="text-[11.5px] font-bold text-slate-700 group-hover:text-blue-950 truncate leading-tight" title="${escaparHtml(eps.nombre)} (${escaparHtml(eps.tipoServicio)})">
                               ${escaparHtml(eps.nombre)}
                           </span>
                           ${badgeServ}
                       </div>`
                    : `<span class="text-xs font-bold text-slate-700 group-hover:text-blue-950 truncate" title="${escaparHtml(eps.nombre)}">
                           ${escaparHtml(eps.nombre)}
                       </span>`;

                htmlCuerpo += `
                    <div class="flex items-center ${rowHeightClass} hover:bg-amber-50/60 transition-colors group ${bgFila}">
                        <!-- Columna Y: Código, Nombre EPS y Tipo de Servicio (Sticky left) -->
                        <div class="w-72 shrink-0 pl-4 pr-3 flex items-center gap-2 select-none sticky left-0 z-20 ${bgFila} group-hover:bg-amber-50/95 transition-colors h-full self-stretch border-r-2 border-stone-200 shadow-[3px_0_6px_-2px_rgba(0,0,0,0.12)]">
                            <span class="inline-block px-1.5 py-0.5 rounded bg-blue-50 text-[#003366] border border-blue-200 text-[10.5px] font-black shrink-0">
                                ${eps.cod}
                            </span>
                            ${labelEpsHtml}
                        </div>

                        <!-- Pista Temporal Eje X con división mensual exacta -->
                        <div style="min-width: ${minTrackWidth}px;" class="flex-1 relative h-full flex items-center">
                            
                            <!-- Cuadrícula de fondo de los 24 años (con 12 subdivisiones para el año expandido) -->
                            <div class="absolute inset-0 flex pointer-events-none items-center">
                `;

                for (let y = ANIO_INICIAL_GANTT; y <= ANIO_FINAL_GANTT; y++) {
                    const yPct = escala.getYearPct(y);
                    const estaExpandido = aniosExpandidosGantt.has(y);

                    if (estaExpandido) {
                        htmlCuerpo += `
                            <div style="width: ${yPct.widthPct}%;" class="h-7 px-0.5 flex">
                                <div class="w-full h-full rounded border-2 border-amber-300 bg-amber-50/25 flex divide-x divide-stone-200">
                        `;
                        for (let m = 0; m < 12; m++) {
                            const bgMes = (m % 2 === 0) ? 'bg-amber-50/35' : 'bg-white/60';
                            htmlCuerpo += `<div class="flex-1 h-full ${bgMes}"></div>`;
                        }
                        htmlCuerpo += `
                                </div>
                            </div>
                        `;
                    } else {
                        const bgVacio = 'bg-stone-50/40 border-stone-200/40';
                        htmlCuerpo += `
                            <div style="width: ${yPct.widthPct}%;" class="h-7 px-0.5">
                                <div class="w-full h-full rounded ${bgVacio} border"></div>
                            </div>
                        `;
                    }
                }

                htmlCuerpo += `
                            </div>

                            <!-- Franja temporal continua si está activada -->
                            ${configFranjaGantt.activa ? `
                                <div class="franja-fen-overlay absolute top-0 bottom-0 z-20 pointer-events-none" 
                                     style="left: ${escala.getLeftPct(mStartFranja)}%; width: ${escala.getWidthPct(mStartFranja, mEndFranja)}%;" 
                                     title="Franja Temporal: ${NOMBRES_MESES_COMPLETOS[configFranjaGantt.mesInicio-1]} ${configFranjaGantt.anioInicio} a ${NOMBRES_MESES_COMPLETOS[configFranjaGantt.mesFin-1]} ${configFranjaGantt.anioFin}"></div>
                            ` : ''}

                            <!-- Bloques de Años Regulatorios posicionados con la escala actual -->
                            <div class="absolute inset-0 flex items-center pointer-events-none">
                `;

                eps.anios.forEach(item => {
                    const blockLeft = escala.getLeftPct(item.startMonthIndex);
                    const blockWidth = escala.getWidthPct(item.startMonthIndex, item.endMonthIndex);

                    const cfgColor = COLORES_PERIODOS_GANTT[item.periodo] || {
                        bg: 'bg-slate-600',
                        border: 'border-slate-700',
                        text: 'text-white',
                        hex: '#475569'
                    };

                    const esPt = item.anio.startsWith('PT');
                    const estado = String(item.estado || '').toLowerCase();
                    const esSuspendido = estado.includes('suspend');
                    const esEnCurso = estado.includes('curso');

                    let estiloClase = '';
                    let iconoEstado = '';
                    let etiquetaAnio = item.anio.replace('Año ', 'A').replace('PT ', 'PT');

                    if (esSuspendido) {
                        estiloClase = 'bg-slate-300 text-slate-700 border-slate-400 font-bold shadow-sm';
                        iconoEstado = '<span class="text-[8.5px] mr-0.5" title="Evaluación suspendida">⏸</span>';
                    } else if (esPt) {
                        estiloClase = `${cfgColor.bg} ${cfgColor.text} border-2 border-amber-300 border-dashed ring-2 ring-amber-400/60 font-black shadow-sm`;
                        iconoEstado = '';
                    } else if (esEnCurso) {
                        estiloClase = `${cfgColor.bg}/90 ${cfgColor.text} ${cfgColor.border} border-dashed shadow-sm`;
                        iconoEstado = '<span class="text-[8px] mr-0.5" title="En curso">⏳</span>';
                    } else {
                        estiloClase = `${cfgColor.bg} ${cfgColor.text} ${cfgColor.border} shadow-sm font-black`;
                    }

                    const estadoTexto = esSuspendido ? 'Evaluación Suspendida (Sin evaluación)' : (item.estado || 'Evaluado');
                    const docRef = item.infFisc || item.infPas || 'Sin informe registrado';
                    const tooltip = `${eps.cod}. ${eps.nombre}${eps.esMultiServicio ? ' (' + eps.tipoServicio + ')' : ''}
${item.periodo} - ${item.anio}${esPt ? ' (Año en Transición)' : ''}
Estado: ${estadoTexto}
Rango Oficial: ${item.rango || 'N/D'}
Quinquenio: ${item.quinquenio || 'N/D'}
Documento: ${docRef}`;

                    htmlCuerpo += `
                        <div class="gantt-bloque-anio absolute h-7 rounded flex items-center justify-center border text-[10px] cursor-pointer select-none pointer-events-auto ${estiloClase}" 
                             style="left: ${blockLeft}%; width: calc(${blockWidth}% - 2px);" 
                             title="${escaparHtml(tooltip)}"
                             onclick="abrirDetalleAnioGantt('${eps.cod}', '${escaparHtml(item.periodo)}', '${escaparHtml(item.anio)}', '${escaparHtml(eps.tipoServicio || '')}')">
                            ${iconoEstado}<span>${etiquetaAnio}</span>
                        </div>
                    `;
                });

                htmlCuerpo += `
                            </div>
                        </div>
                    </div>
                `;
            });

            cuerpoEl.innerHTML = htmlCuerpo;
        }

        function abrirDetalleAnioGantt(codEps, periodo, anio, tipoServicio) {
            cerrarModalGantt();
            navegarDesdePortada('matriz');

            setTimeout(() => {
                if (dropdownEpsMatrizInstance) {
                    const epsMatch = (db_informes || []).find(item => normalizarCodigoEps(item.Cod_EP) === codEps);
                    if (epsMatch) {
                        const nombre = (codEps === '008') ? 'UE AGUA TUMBES' : epsMatch.Nombre_EPS;
                        const etiqueta = `${codEps}. ${nombre}`;
                        dropdownEpsMatrizInstance.setValor([etiqueta]);
                        const selServMatriz = document.getElementById('filtro-servicio-matriz');
                        if (selServMatriz) {
                            selServMatriz.value = tipoServicio || '';
                        }
                        if (typeof actualizarPeriodosMatriz === 'function') {
                            actualizarPeriodosMatriz();
                        }
                        if (typeof renderizarMatrizInformes === 'function') {
                            renderizarMatrizInformes();
                        }
                    }
                }
            }, 120);
        }

