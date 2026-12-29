// =========================================================================
// UX & NAVEGACIÓN: Portada, sidebar responsive, URL hash, toasts, Ctrl+K y arranque
// =========================================================================

// -------------------------------------------------------------------------
// 1. SISTEMA DE NOTIFICACIONES TOAST (Modern Web Guidance: persistent-toast-notifications)
// -------------------------------------------------------------------------
function mostrarToast(mensaje, tipo = 'info', duracionMs = 4500) {
    const region = document.getElementById('toast-region');
    const liveEl = document.getElementById('toast-aria-live');
    if (!region) {
        if (typeof console !== 'undefined') console.info('[SUNASS]', mensaje);
        return;
    }

    const iconos = {
        success: '✅',
        warning: '⚠️',
        error: '❌',
        info: 'ℹ️'
    };

    const toast = document.createElement('div');
    toast.className = 'sunass-toast';
    toast.setAttribute('data-tipo', tipo);
    toast.setAttribute('popover', 'manual');

    const iconoSpan = document.createElement('span');
    iconoSpan.setAttribute('aria-hidden', 'true');
    iconoSpan.textContent = iconos[tipo] || iconos.info;

    const textoSpan = document.createElement('span');
    textoSpan.className = 'flex-1';
    textoSpan.textContent = String(mensaje || '');

    const btnCerrar = document.createElement('button');
    btnCerrar.type = 'button';
    btnCerrar.className = 'sunass-toast-close';
    btnCerrar.setAttribute('aria-label', 'Cerrar notificación');
    btnCerrar.textContent = '×';

    toast.appendChild(iconoSpan);
    toast.appendChild(textoSpan);
    toast.appendChild(btnCerrar);
    region.appendChild(toast);

    const cerrarToast = () => {
        if (toast._timer) clearTimeout(toast._timer);
        const eraFoco = toast.contains(document.activeElement);
        toast.classList.remove('is-visible');
        if (typeof toast.hidePopover === 'function') {
            try { toast.hidePopover(); } catch (_) {}
        }
        setTimeout(() => {
            const sig = toast.nextElementSibling || toast.previousElementSibling;
            toast.remove();
            if (eraFoco && sig) {
                const sigBtn = sig.querySelector('.sunass-toast-close');
                if (sigBtn) sigBtn.focus();
            }
        }, 200);
    };

    btnCerrar.addEventListener('click', cerrarToast);

    if (typeof toast.showPopover === 'function') {
        try { toast.showPopover(); } catch (_) {}
    }
    requestAnimationFrame(() => toast.classList.add('is-visible'));

    // Anuncio accesible
    if (typeof document.ariaNotify === 'function') {
        try { document.ariaNotify(String(mensaje || '')); } catch (_) {}
    } else if (liveEl) {
        liveEl.textContent = '';
        setTimeout(() => { liveEl.textContent = String(mensaje || ''); }, 20);
    }

    // Pausar cierre automático mientras el usuario interactúa o enfoca el toast
    if (duracionMs > 0) {
        let timer = setTimeout(cerrarToast, duracionMs);
        toast._timer = timer;
        const pausar = () => { if (toast._timer) { clearTimeout(toast._timer); toast._timer = null; } };
        const reanudar = () => {
            if (!toast.contains(document.activeElement)) {
                pausar();
                toast._timer = setTimeout(cerrarToast, 2200);
            }
        };
        toast.addEventListener('mouseenter', pausar);
        toast.addEventListener('focusin', pausar);
        toast.addEventListener('mouseleave', reanudar);
        toast.addEventListener('focusout', reanudar);
    }
}

// -------------------------------------------------------------------------
// 2. BUSCADOR GLOBAL RÁPIDO (Ctrl+K)
// -------------------------------------------------------------------------
let indiceBuscadorGlobal = null;
let resultadosBuscadorActuales = [];
let idxResultadoActivoBuscador = -1;

function construirIndiceBuscadorGlobal() {
    if (indiceBuscadorGlobal) return indiceBuscadorGlobal;
    const idx = [];

    // 1. Empresas Prestadoras (50)
    const epsVistas = new Set();
    if (Array.isArray(db_global)) {
        db_global.forEach(d => {
            const cod = normalizarCodigoEps(d.Cod_EP);
            if (!cod || epsVistas.has(cod)) return;
            epsVistas.add(cod);
            idx.push({
                categoria: 'EPS',
                titulo: `${cod}. ${d.Nombre_EPS}`,
                subtitulo: `${d.Departamento || 'Sin región'} • Tamaño ${d.Tamano_EPS || '-'}`,
                search: `${cod} ${d.Nombre_EPS} ${d.Departamento || ''}`.toLowerCase(),
                accion: 'eps',
                codEps: cod
            });
        });
    }

    // 2. Informes y Resoluciones (db_informes)
    const docsVistos = new Set();
    if (Array.isArray(db_informes)) {
        const campos = [
            ['Inf_Fisc_Inicial', 'Inf_Fisc_Inicial_Link', 'Fisc. Inicial'],
            ['Inf_Fisc_Final', 'Inf_Fisc_Final_Link', 'Fisc. Final'],
            ['Inf_Fiscalizacion', 'Inf_Fiscalizacion_Link', 'Fiscalización'],
            ['Inf_Fisc_Complementario', 'Inf_Fisc_Complementario_Link', 'Fisc. Comp.'],
            ['Inf_Fisc_MedidasCorrectivas', 'Inf_Fisc_MedidasCorrectivas_Link', 'Med. Correctivas'],
            ['Inf_PAS_Instruccion', 'Inf_PAS_Instruccion_Link', 'PAS Instrucción'],
            ['Inf_PAS_Complementario', 'Inf_PAS_Complementario_Link', 'PAS Comp.'],
            ['Inf_PAS_Decision', 'Inf_PAS_Decision_Link', 'PAS Decisión'],
            ['Recurso_Reconsideracion', 'Recurso_Reconsideracion_Link', 'Reconsideración'],
            ['Recurso_Apelacion', 'Recurso_Apelacion_Link', 'Apelación']
        ];
        db_informes.forEach(r => {
            const cod = normalizarCodigoEps(r.Cod_EP);
            campos.forEach(([txtK, lnkK, etiq]) => {
                const txt = r[txtK];
                if (!txt || String(txt).trim() === '' || String(txt).trim() === '-') return;
                const limpio = String(txt).replace(/\s+/g, ' ').trim();
                const key = `${cod}|${r.Periodo_Regulatorio}|${r.Año_Regulatorio}|${limpio}`;
                if (docsVistos.has(key)) return;
                docsVistos.add(key);
                idx.push({
                    categoria: 'Informe',
                    titulo: limpio,
                    subtitulo: `${cod}. ${r.Nombre_EPS || ''} • ${r.Periodo_Regulatorio} • ${r.Año_Regulatorio} • ${etiq}`,
                    search: `${limpio} ${cod} ${r.Nombre_EPS || ''} ${r.Periodo_Regulatorio} ${r.Año_Regulatorio} ${etiq}`.toLowerCase(),
                    accion: 'informe',
                    codEps: cod,
                    link: r[lnkK] || '',
                    query: limpio
                });
            });
        });
    }

    // 3. Estudios Tarifarios
    if (typeof db_estudios_tarifarios !== 'undefined' && Array.isArray(db_estudios_tarifarios)) {
        db_estudios_tarifarios.forEach(e => {
            const cod = String(e.cod_ep || '').padStart(3, '0');
            idx.push({
                categoria: 'Estudio',
                titulo: `ET ${e.periodo || ''} (${e.quinquenio || '-'}) — ${e.ep || ''}`,
                subtitulo: `${cod} • ${e.estado || '-'} • ${e.tipo_servicio || 'Agua y Saneamiento'}`,
                search: `et estudio tarifario ${cod} ${e.ep || ''} ${e.periodo || ''} ${e.quinquenio || ''} ${e.estado || ''} ${e.comentario || ''}`.toLowerCase(),
                accion: 'estudio',
                codEps: cod,
                link: e.link || ''
            });
        });
    }

    // 4. RCD
    if (typeof db_resoluciones_cd !== 'undefined' && Array.isArray(db_resoluciones_cd)) {
        db_resoluciones_cd.forEach(r => {
            const cod = String(r.cod_ep || '').padStart(3, '0');
            const num = r.rcd_num || 'RCD';
            idx.push({
                categoria: 'RCD',
                titulo: `${num} — ${r.ep || ''}`,
                subtitulo: `${cod} • ${r.periodo || ''} (${r.quinquenio || '-'}) • ${r.tipo || ''}`,
                search: `rcd resolucion ${num} ${cod} ${r.ep || ''} ${r.titulo || ''} ${r.periodo || ''} ${r.quinquenio || ''} ${r.comentario || ''}`.toLowerCase(),
                accion: 'rcd',
                codEps: cod,
                link: r.link || '',
                query: num
            });
        });
    }

    indiceBuscadorGlobal = idx;
    return idx;
}

function abrirBuscadorGlobal() {
    const modal = document.getElementById('modal-buscador-global');
    const input = document.getElementById('input-buscador-global');
    if (!modal || !input) return;
    construirIndiceBuscadorGlobal();
    modal.classList.remove('hidden');
    modal.classList.add('flex');
    input.value = '';
    actualizarResultadosBuscador('');
    setTimeout(() => input.focus(), 20);
}

function cerrarBuscadorGlobal() {
    const modal = document.getElementById('modal-buscador-global');
    if (!modal) return;
    modal.classList.add('hidden');
    modal.classList.remove('flex');
}

function actualizarResultadosBuscador(query) {
    const cont = document.getElementById('lista-resultados-buscador');
    if (!cont) return;
    const q = String(query || '').trim().toLowerCase();
    const idx = construirIndiceBuscadorGlobal();

    if (!q) {
        resultadosBuscadorActuales = idx.filter(x => x.categoria === 'EPS').slice(0, 12);
    } else {
        const terminos = q.split(/\s+/).filter(Boolean);
        resultadosBuscadorActuales = idx
            .filter(item => terminos.every(t => item.search.includes(t)))
            .slice(0, 24);
    }
    idxResultadoActivoBuscador = resultadosBuscadorActuales.length > 0 ? 0 : -1;
    renderizarResultadosBuscador();
}

function renderizarResultadosBuscador() {
    const cont = document.getElementById('lista-resultados-buscador');
    if (!cont) return;
    if (resultadosBuscadorActuales.length === 0) {
        cont.innerHTML = '<div class="py-10 text-center text-sm text-slate-400 italic">No se encontraron resultados. Prueba con un código de EPS, número de informe o RCD.</div>';
        return;
    }
    const badgeCls = {
        EPS: 'bg-blue-100 text-blue-800 border-blue-200',
        Informe: 'bg-emerald-100 text-emerald-800 border-emerald-200',
        Estudio: 'bg-cyan-100 text-cyan-800 border-cyan-200',
        RCD: 'bg-indigo-100 text-indigo-800 border-indigo-200'
    };
    cont.innerHTML = resultadosBuscadorActuales.map((it, i) => {
        const activo = i === idxResultadoActivoBuscador;
        return `<button type="button" onclick="ejecutarResultadoBuscador(${i})" class="w-full text-left px-4 py-2.5 flex items-start gap-3 border-b border-slate-100 transition cursor-pointer ${activo ? 'bg-blue-50' : 'hover:bg-slate-50'}">
            <span class="mt-0.5 shrink-0 px-2 py-0.5 rounded text-[10px] font-bold border ${badgeCls[it.categoria] || badgeCls.EPS}">${it.categoria}</span>
            <div class="min-w-0 flex-1">
                <div class="text-sm font-bold text-slate-800 truncate">${escaparHtml(it.titulo)}</div>
                <div class="text-xs text-slate-500 truncate">${escaparHtml(it.subtitulo)}</div>
            </div>
            ${it.link && it.link.startsWith('http') ? '<span class="text-xs text-blue-500 font-bold shrink-0">↗</span>' : ''}
        </button>`;
    }).join('');
}

function ejecutarResultadoBuscador(i) {
    const it = resultadosBuscadorActuales[i];
    if (!it) return;
    cerrarBuscadorGlobal();

    const portada = document.getElementById('pantalla-portada');
    if (portada) {
        portada.classList.remove('opacity-100', 'pointer-events-auto');
        portada.classList.add('opacity-0', 'pointer-events-none');
    }

    if (it.accion === 'eps') {
        seleccionarEpsEnTableroPorCodigo(it.codEps);
        cambiarModulo('tablero');
    } else if (it.accion === 'informe') {
        cambiarModulo('matriz');
        const qEl = document.getElementById('busqueda-rapida-matriz');
        if (qEl) qEl.value = it.query || '';
        renderizarMatrizInformes();
    } else if (it.accion === 'estudio') {
        cambiarModulo('estudios');
        const qEl = document.getElementById('busqueda-rapida-estudios');
        if (qEl) qEl.value = it.codEps || '';
        renderizarMatrizEstudios();
    } else if (it.accion === 'rcd') {
        cambiarModulo('rcd');
        const qEl = document.getElementById('busqueda-rapida-rcd');
        if (qEl) qEl.value = it.query || '';
        renderizarMatrizRcd();
    }
}

function seleccionarEpsEnTableroPorCodigo(codEps, periodoDeseado = null, etapaDeseada = null) {
    const selEps = document.getElementById('filtro-eps');
    if (!selEps) return;
    const targetCod = normalizarCodigoEps(codEps);
    const opt = Array.from(selEps.options).find(o => normalizarCodigoEps(o.value) === targetCod);
    if (!opt) return;
    selEps.value = opt.value;
    if (dropdownEpsTableroInstance && typeof dropdownEpsTableroInstance.setValor === 'function') {
        dropdownEpsTableroInstance.setValor(opt.value);
    }
    selEps.dispatchEvent(new Event('change'));
    if (periodoDeseado) {
        const selPer = document.getElementById('filtro-periodo');
        if (selPer) {
            const perNorm = periodoDeseado.replace(/-/g, ' ');
            const optP = Array.from(selPer.options).find(o => o.value === perNorm);
            if (optP) {
                selPer.value = optP.value;
                selPer.dispatchEvent(new Event('change'));
            }
        }
    }
    if (etapaDeseada) {
        etapaSeleccionadaGlobal = etapaDeseada;
        actualizarBotonesEtapa();
        renderizarSoloTabla();
    }
}

// -------------------------------------------------------------------------
// 3. PERSISTENCIA EN URL HASH (Deep-linking compartible)
// -------------------------------------------------------------------------
let suprimiendoHashSync = false;

function sincronizarHashUrl() {
    if (suprimiendoHashSync || !dashboardIniciado) return;
    const portada = document.getElementById('pantalla-portada');
    if (portada && portada.classList.contains('opacity-100')) return;

    let hash = `#${moduloActual}`;
    if (moduloActual === 'tablero') {
        const epsVal = document.getElementById('filtro-eps')?.value || '';
        const cod = normalizarCodigoEps(epsVal);
        const per = (document.getElementById('filtro-periodo')?.value || '').replace(/\s+/g, '-');
        const etapa = etapaSeleccionadaGlobal || 'RESULTADO_ACTUAL';
        if (cod && per) hash = `#tablero/${cod}/${per}/${etapa}`;
    }
    try {
        history.replaceState(null, '', hash);
    } catch (_) {
        // Fallback silencioso si el navegador restringe replaceState en file://
    }
}

function aplicarEstadoDesdeHash() {
    const raw = (window.location.hash || '').replace(/^#/, '').trim();
    if (!raw) return;
    const partes = raw.split('/').filter(Boolean);
    const mod = partes[0];
    const validos = ['tablero', 'evaluacion', 'matriz', 'documentos', 'estudios', 'rcd', 'reportes', 'gantt'];
    if (!validos.includes(mod)) return;

    suprimiendoHashSync = true;
    const portada = document.getElementById('pantalla-portada');
    if (portada) {
        portada.classList.remove('opacity-100', 'pointer-events-auto');
        portada.classList.add('opacity-0', 'pointer-events-none');
    }

    if (mod === 'tablero' || mod === 'evaluacion') {
        cambiarModulo('tablero');
        if (partes[1]) {
            seleccionarEpsEnTableroPorCodigo(partes[1], partes[2] || null, partes[3] || null);
        }
    } else {
        cambiarModulo(mod);
    }
    suprimiendoHashSync = false;
}

function copiarEnlaceActual() {
    sincronizarHashUrl();
    const url = window.location.href;
    const ok = () => mostrarToast('Enlace directo copiado al portapapeles.', 'success');
    if (navigator.clipboard && typeof navigator.clipboard.writeText === 'function') {
        navigator.clipboard.writeText(url).then(ok).catch(() => {
            fallbackCopiarTexto(url);
            ok();
        });
    } else {
        fallbackCopiarTexto(url);
        ok();
    }
}

function fallbackCopiarTexto(texto) {
    const ta = document.createElement('textarea');
    ta.value = texto;
    ta.style.position = 'fixed';
    ta.style.opacity = '0';
    document.body.appendChild(ta);
    ta.select();
    try { document.execCommand('copy'); } catch (_) {}
    document.body.removeChild(ta);
}

// -------------------------------------------------------------------------
// 4. NAVEGACIÓN, PORTADA, SIDEBAR RESPONSIVE Y ARRANQUE
// -------------------------------------------------------------------------
function navegarDesdePortada(destino) {
    const portada = document.getElementById('pantalla-portada');
    if (portada) {
        portada.classList.remove('opacity-100', 'pointer-events-auto');
        portada.classList.add('opacity-0', 'pointer-events-none');
    }

    if (destino === 'tablero' || destino === 'evaluacion') {
        cambiarModulo('tablero');
        const mainTablero = document.querySelector('#modulo-tablero main');
        if (mainTablero) mainTablero.scrollTo({ top: 0, behavior: 'smooth' });
    } else if (destino === 'gantt') {
        cambiarModulo('gantt');
        const mainGantt = document.querySelector('#modulo-gantt main');
        if (mainGantt) mainGantt.scrollTo({ top: 0, behavior: 'smooth' });
    } else if (destino === 'matriz' || destino === 'documentos') {
        cambiarModulo('matriz');
        const mainMatriz = document.querySelector('#modulo-matriz main');
        if (mainMatriz) mainMatriz.scrollTo({ top: 0, behavior: 'smooth' });
    } else if (destino === 'estudios') {
        cambiarModulo('estudios');
        const mainEst = document.querySelector('#modulo-estudios main');
        if (mainEst) mainEst.scrollTo({ top: 0, behavior: 'smooth' });
    } else if (destino === 'rcd') {
        cambiarModulo('rcd');
        const mainRcd = document.querySelector('#modulo-rcd main');
        if (mainRcd) mainRcd.scrollTo({ top: 0, behavior: 'smooth' });
    } else if (destino === 'reportes') {
        cambiarModulo('reportes');
    }
}

function volverAPortada() {
    const portada = document.getElementById('pantalla-portada');
    if (portada) {
        portada.classList.remove('opacity-0', 'pointer-events-none');
        portada.classList.add('opacity-100', 'pointer-events-auto');
        portada.scrollTo({ top: 0, behavior: 'smooth' });
    }

    ['modulo-tablero', 'modulo-matriz', 'modulo-reportes', 'modulo-estudios', 'modulo-rcd', 'modulo-gantt'].forEach(id => {
        const m = document.getElementById(id);
        if (m) {
            m.classList.remove('opacity-100', 'z-10');
            m.classList.add('opacity-0', 'z-0', 'pointer-events-none');
        }
    });

    ['nav-sidebar-general', 'nav-sidebar-documentos', 'nav-sidebar-gantt'].forEach(id => {
        const nav = document.getElementById(id);
        if (nav) nav.classList.add('hidden');
    });

    document.querySelectorAll('[id^="menu-dropdown-"]').forEach(m => m.classList.add('hidden'));
    document.querySelectorAll('[id^="arrow-trigger-"]').forEach(a => a.classList.remove('rotate-180'));
    try { history.replaceState(null, '', '#'); } catch (_) {}
}

function actualizarKpisPortada() {
    try {
        const kpiPr = document.getElementById('portada-kpi-pr');
        const kpiInf = document.getElementById('portada-kpi-inf');
        const kpiEps = document.getElementById('portada-kpi-eps');

        if (kpiPr && typeof db_global !== 'undefined' && db_global.length) {
            const totalPR = new Set(db_global.map(d => d.Cod_EP + '_' + d.Periodo_Regulatorio)).size;
            kpiPr.textContent = totalPR || '148';
        }
        if (kpiInf && typeof db_informes !== 'undefined') {
            const colsDoc = [
                'Inf_Fisc_Inicial', 'Inf_Fisc_Final', 'Inf_Fiscalizacion', 'Inf_Fisc_Complementario',
                'Inf_Fisc_MedidasCorrectivas', 'Inf_PAS_Instruccion', 'Inf_PAS_Complementario',
                'Inf_PAS_Decision', 'Recurso_Reconsideracion', 'Recurso_Apelacion'
            ];
            let totalDocs = 0;
            db_informes.forEach(row => {
                colsDoc.forEach(c => {
                    const val = row[c];
                    if (val && String(val).trim() !== '' && String(val).trim() !== '-' && !String(val).toUpperCase().includes('TENTATIV')) {
                        totalDocs++;
                    }
                });
            });
            kpiInf.textContent = totalDocs ? totalDocs.toLocaleString('es-PE') : '1,537';
        }
        if (kpiEps && typeof db_global !== 'undefined' && db_global.length) {
            const totalEPS = new Set(db_global.map(d => d.Cod_EP)).size;
            kpiEps.textContent = totalEPS || '50';
        }
        const fechaActEl = document.getElementById('portada-fecha-actualizacion');
        if (fechaActEl && typeof METADATOS_COMPILATORIO !== 'undefined' && METADATOS_COMPILATORIO && METADATOS_COMPILATORIO.fecha_actualizacion_texto) {
            fechaActEl.textContent = METADATOS_COMPILATORIO.fecha_actualizacion_texto;
        }
    } catch (err) {
        console.warn('Error al actualizar KPIs de la portada:', err);
    }
}

function initDashboard() {
    if (dashboardIniciado) return;

    if (typeof sunassData !== 'undefined') {
        db_global = sunassData;
    } else if (typeof baseDatosNacional !== 'undefined') {
        db_global = baseDatosNacional;
    } else {
        document.getElementById('tabla-cuerpo').innerHTML =
            '<tr><td colspan="21" class="text-center py-10 text-red-500 font-bold">Error: Asegúrese de que el archivo datos_sunass.js esté en la misma carpeta.</td></tr>';
        return;
    }

    if (typeof matrizInformesNacional !== 'undefined') {
        db_informes = matrizInformesNacional;
        construirMapaInformes();
    }

    construirIndicesGlobales();
    dashboardIniciado = true;

    // En pantallas <= 1024px iniciar con el drawer colapsado
    if (window.innerWidth <= 1024) {
        document.body.classList.add('sidebar-colapsado');
    }

    actualizarKpisPortada();
    llenarFiltrosTablero();
    dibujarOpcionesColumnas();

    if (typeof db_estudios_tarifarios !== 'undefined') {
        inicializarFiltrosEstudios();
    }
    if (typeof db_resoluciones_cd !== 'undefined') {
        inicializarFiltrosRcd();
    }

    // Activar deep-linking desde la URL si hay hash
    aplicarEstadoDesdeHash();

    // Atajos globales de teclado (Ctrl+K y Escape priorizado)
    document.addEventListener('keydown', (e) => {
        if ((e.ctrlKey || e.metaKey) && e.key.toLowerCase() === 'k') {
            e.preventDefault();
            const modalBusc = document.getElementById('modal-buscador-global');
            if (modalBusc && !modalBusc.classList.contains('hidden')) {
                cerrarBuscadorGlobal();
            } else {
                abrirBuscadorGlobal();
            }
            return;
        }

        const modalBusc = document.getElementById('modal-buscador-global');
        if (modalBusc && !modalBusc.classList.contains('hidden')) {
            if (e.key === 'Escape') {
                cerrarBuscadorGlobal();
                return;
            }
            if (e.key === 'ArrowDown' && resultadosBuscadorActuales.length > 0) {
                e.preventDefault();
                idxResultadoActivoBuscador = (idxResultadoActivoBuscador + 1) % resultadosBuscadorActuales.length;
                renderizarResultadosBuscador();
                return;
            }
            if (e.key === 'ArrowUp' && resultadosBuscadorActuales.length > 0) {
                e.preventDefault();
                idxResultadoActivoBuscador = (idxResultadoActivoBuscador - 1 + resultadosBuscadorActuales.length) % resultadosBuscadorActuales.length;
                renderizarResultadosBuscador();
                return;
            }
            if (e.key === 'Enter' && idxResultadoActivoBuscador >= 0) {
                e.preventDefault();
                ejecutarResultadoBuscador(idxResultadoActivoBuscador);
                return;
            }
        }

        if (e.key !== 'Escape') return;
        const menusAbiertos = Array.from(document.querySelectorAll('[id^="menu-dropdown-"]:not(.hidden)'));
        if (menusAbiertos.length > 0) {
            menusAbiertos.forEach(m => m.classList.add('hidden'));
            document.querySelectorAll('[id^="btn-trigger-"]').forEach(b => b.setAttribute('aria-expanded', 'false'));
            document.querySelectorAll('[id^="arrow-trigger-"]').forEach(a => a.classList.remove('rotate-180'));
            return;
        }
        const modalComp = document.getElementById('modal-comparador-etapas');
        if (modalComp && !modalComp.classList.contains('hidden')) {
            cerrarComparadorEtapas();
            return;
        }
        const modalDl = document.getElementById('modal-descargar-informes');
        if (modalDl && !modalDl.classList.contains('hidden')) {
            cerrarModalDescargarInformes();
            return;
        }
        if (window.innerWidth <= 1024 && !document.body.classList.contains('sidebar-colapsado')) {
            toggleSidebar();
        }
    });
}

function toggleSidebar() {
    const body = document.body;
    body.classList.toggle('sidebar-colapsado');
    const estaColapsado = body.classList.contains('sidebar-colapsado');

    const iconoFlotante = document.getElementById('icono-flotante-sidebar');
    const btnFlotante = document.getElementById('btn-flotante-sidebar');
    if (btnFlotante) btnFlotante.setAttribute('aria-expanded', estaColapsado ? 'false' : 'true');
    if (iconoFlotante) {
        if (estaColapsado) {
            iconoFlotante.innerHTML = '<path stroke-linecap="round" stroke-linejoin="round" stroke-width="2.5" d="M9 5l7 7-7 7"/>';
            if (btnFlotante) btnFlotante.title = "Expandir panel lateral";
        } else {
            iconoFlotante.innerHTML = '<path stroke-linecap="round" stroke-linejoin="round" stroke-width="2.5" d="M15 19l-7-7 7-7"/>';
            if (btnFlotante) btnFlotante.title = "Contraer panel lateral";
        }
    }

    setTimeout(() => {
        if (typeof miGraficoICG !== 'undefined' && miGraficoICG) {
            miGraficoICG.resize();
        }
        if (typeof misGraficosICI !== 'undefined' && Array.isArray(misGraficosICI)) {
            misGraficosICI.forEach(g => { if (g) g.resize(); });
        }
    }, 320);
}

let moduloActual = 'tablero';

function cambiarModulo(modulo) {
    moduloActual = modulo;
    const modTablero = document.getElementById('modulo-tablero');
    const modMatriz = document.getElementById('modulo-matriz');
    const modReportes = document.getElementById('modulo-reportes');
    const modEstudios = document.getElementById('modulo-estudios');
    const modRcd = document.getElementById('modulo-rcd');
    const modGantt = document.getElementById('modulo-gantt');

    const panelTablero = document.getElementById('panel-filtros-tablero');
    const panelMatriz = document.getElementById('panel-filtros-matriz');
    const panelReportes = document.getElementById('panel-filtros-reportes');
    const panelEstudios = document.getElementById('panel-filtros-estudios');
    const panelRcd = document.getElementById('panel-filtros-rcd');
    const panelGantt = document.getElementById('panel-filtros-gantt');

    const navGeneral = document.getElementById('nav-sidebar-general');
    const navDocs = document.getElementById('nav-sidebar-documentos');
    const navGantt = document.getElementById('nav-sidebar-gantt');

    const btnTablero = document.getElementById('btn-mod-tablero');
    const btnReportes = document.getElementById('btn-mod-reportes');

    const btnDocInformes = document.getElementById('btn-doc-informes');
    const btnDocEstudios = document.getElementById('btn-doc-estudios');
    const btnDocRcd = document.getElementById('btn-doc-rcd');

    [modTablero, modMatriz, modReportes, modEstudios, modRcd, modGantt].forEach(m => {
        if (m) {
            m.classList.remove('opacity-100', 'z-10');
            m.classList.add('opacity-0', 'z-0', 'pointer-events-none');
        }
    });

    [panelTablero, panelMatriz, panelReportes, panelEstudios, panelRcd, panelGantt].forEach(p => {
        if (p) p.classList.add('hidden');
    });

    if (navGeneral) navGeneral.classList.add('hidden');
    if (navDocs) navDocs.classList.add('hidden');
    if (navGantt) navGantt.classList.add('hidden');

    const inactiveGeneral = "py-1.5 px-1 text-xs font-bold rounded text-gray-400 hover:text-white transition-colors text-center truncate cursor-pointer";
    if (btnTablero) btnTablero.className = inactiveGeneral;
    if (btnReportes) btnReportes.className = inactiveGeneral;

    const inactiveDoc = "py-2 px-1 text-[10.5px] font-bold rounded-lg transition-all flex flex-col items-center justify-center text-center text-gray-300 hover:text-white hover:bg-slate-800/80 cursor-pointer";
    if (btnDocInformes) btnDocInformes.className = inactiveDoc;
    if (btnDocEstudios) btnDocEstudios.className = inactiveDoc;
    if (btnDocRcd) btnDocRcd.className = inactiveDoc;

    document.querySelectorAll('[id^="menu-dropdown-"]').forEach(m => m.classList.add('hidden'));
    document.querySelectorAll('[id^="btn-trigger-"]').forEach(b => b.setAttribute('aria-expanded', 'false'));
    document.querySelectorAll('[id^="arrow-trigger-"]').forEach(a => a.classList.remove('rotate-180'));

    const contServTablero = document.getElementById('contenedor-filtro-servicio-tablero');

    if (modulo === 'gantt') {
        if (modGantt) {
            modGantt.classList.replace('opacity-0', 'opacity-100');
            modGantt.classList.replace('z-0', 'z-10');
            modGantt.classList.remove('pointer-events-none');
        }
        if (panelGantt) panelGantt.classList.remove('hidden');
        if (navGantt) navGantt.classList.remove('hidden');

        if (typeof inicializarFiltrosGantt === 'function') inicializarFiltrosGantt();
        renderizarDiagramaGantt();
    } else if (modulo === 'matriz' || modulo === 'estudios' || modulo === 'rcd' || modulo === 'documentos') {
        if (navGeneral) navGeneral.classList.add('hidden');
        if (navDocs) navDocs.classList.remove('hidden');

        if (modulo === 'matriz' || modulo === 'documentos') {
            if (modMatriz) {
                modMatriz.classList.replace('opacity-0', 'opacity-100');
                modMatriz.classList.replace('z-0', 'z-10');
                modMatriz.classList.remove('pointer-events-none');
            }
            if (panelMatriz) panelMatriz.classList.remove('hidden');
            if (btnDocInformes) btnDocInformes.className = "py-2 px-1 text-[10.5px] font-bold rounded-lg transition-all flex flex-col items-center justify-center text-center bg-emerald-600 text-white shadow-sm cursor-pointer";
            if (typeof actualizarPeriodosMatriz === 'function') actualizarPeriodosMatriz();
            if (typeof aplicarEstadoGuardadoResumenDocs === 'function') aplicarEstadoGuardadoResumenDocs();
            renderizarMatrizInformes();
        } else if (modulo === 'estudios') {
            if (modEstudios) {
                modEstudios.classList.replace('opacity-0', 'opacity-100');
                modEstudios.classList.replace('z-0', 'z-10');
                modEstudios.classList.remove('pointer-events-none');
            }
            if (panelEstudios) panelEstudios.classList.remove('hidden');
            if (btnDocEstudios) btnDocEstudios.className = "py-2 px-1 text-[10.5px] font-bold rounded-lg transition-all flex flex-col items-center justify-center text-center bg-blue-600 text-white shadow-sm cursor-pointer";
            renderizarMatrizEstudios();
        } else if (modulo === 'rcd') {
            if (modRcd) {
                modRcd.classList.replace('opacity-0', 'opacity-100');
                modRcd.classList.replace('z-0', 'z-10');
                modRcd.classList.remove('pointer-events-none');
            }
            if (panelRcd) panelRcd.classList.remove('hidden');
            if (btnDocRcd) btnDocRcd.className = "py-2 px-1 text-[10.5px] font-bold rounded-lg transition-all flex flex-col items-center justify-center text-center bg-indigo-600 text-white shadow-sm cursor-pointer";
            renderizarMatrizRcd();
        }
    } else {
        if (navGeneral) navGeneral.classList.remove('hidden');
        if (navDocs) navDocs.classList.add('hidden');

        if (modulo === 'tablero') {
            if (modTablero) {
                modTablero.classList.replace('opacity-0', 'opacity-100');
                modTablero.classList.replace('z-0', 'z-10');
                modTablero.classList.remove('pointer-events-none');
            }
            if (panelTablero) panelTablero.classList.remove('hidden');

            const codTablero = normalizarCodigoEps(document.getElementById('filtro-eps') ? document.getElementById('filtro-eps').value : "");
            if (contServTablero) {
                if (codTablero === '026' || codTablero === '028') contServTablero.classList.remove('hidden');
                else contServTablero.classList.add('hidden');
            }

            if (btnTablero) btnTablero.className = "py-1.5 px-1 text-xs font-bold rounded bg-blue-600 text-white transition-colors shadow-sm text-center truncate cursor-pointer";
        } else if (modulo === 'reportes') {
            if (modReportes) {
                modReportes.classList.replace('opacity-0', 'opacity-100');
                modReportes.classList.replace('z-0', 'z-10');
                modReportes.classList.remove('pointer-events-none');
            }
            if (panelReportes) panelReportes.classList.remove('hidden');
            if (contServTablero) contServTablero.classList.add('hidden');
            if (btnReportes) btnReportes.className = "py-1.5 px-1 text-xs font-bold rounded bg-indigo-600 text-white transition-colors shadow-sm text-center truncate cursor-pointer";
            if (!reporteInicializado) {
                reporteInicializado = true;
                generarReporte();
            }
        }
    }

    if (window.innerWidth <= 1024) {
        document.body.classList.add('sidebar-colapsado');
    }
    sincronizarHashUrl();
}

if (document.readyState === 'loading') {
    document.addEventListener('DOMContentLoaded', initDashboard);
} else {
    initDashboard();
}
window.addEventListener('load', initDashboard);
