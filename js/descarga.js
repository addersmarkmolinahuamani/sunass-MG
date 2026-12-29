// =========================================================================
// MÓDULO DESCARGA: Descarga masiva ordenada y pausable (.bat)
// =========================================================================
        // =========================================================================
        // DESCARGA MASIVA ORDENADA Y PAUSABLE DE INFORMES FILTRADOS (REPORTES ICG)
        // =========================================================================
        const PREFIJOS_ETAPA_DESCARGA = {
            'Fiscalización Inicial': '01_FiscIni',
            'Fiscalización Final': '02_FiscFin',
            'Fiscalización': '03_Fisc',
            'Fisc. Complementario': '04_FiscComp',
            'Medidas Correctivas': '05_MedCorr',
            'PAS Instrucción': '06_PAS_Inst',
            'PAS Complementario': '07_PAS_Comp',
            'PAS Decisión': '08_PAS_Dec',
            'Recurso Reconsideración': '09_Recons',
            'Recurso Apelación': '10_Apel'
        };

        function limpiarNombreArchivoWin(str, maxLen = 58) {
            let s = String(str || '').replace(/[\r\n]+/g, ' ').replace(/[<>:"/\\|?*\x00-\x1F]/g, '').replace(/\s+/g, ' ').trim();
            s = s.replace(/[. ]+$/g, '');
            if (s.length > maxLen) s = s.slice(0, maxLen).trim().replace(/[. ]+$/g, '');
            return s || 'Documento';
        }

        function recolectarInformesFiltradosParaDescarga() {
            const dataFiltrada = obtenerDatosFiltradosReporte();
            const items = [];
            const epsSet = new Set();
            let sinLink = 0;
            const vistosUrl = new Set();
            const contadorNombres = new Map();

            dataFiltrada.forEach(fila => {
                const cod = normalizarCodigoEps(fila.Cod_EP);
                const nom = String(fila.Nombre_EPS || '').replace(/\s+/g, ' ').trim();
                const epsFolder = limpiarNombreArchivoWin(`${cod}. ${nom}`, 42);
                const quinq = obtenerQuinquenioFila(fila);
                const srv = String(fila.Tipo_Servicio || 'Agua y Saneamiento').trim();
                const esAS = srv.toLowerCase().includes('subterr');
                const basePer = (quinq && quinq !== '-') ? `${fila.Periodo_Regulatorio} (${quinq})` : `${fila.Periodo_Regulatorio}`;
                const perFolder = esAS
                    ? `${limpiarNombreArchivoWin(basePer, 18)} - Aguas Subt`
                    : limpiarNombreArchivoWin(basePer, 32);
                const rangoAn = obtenerRangoAnioFila(fila);
                const anioFolder = limpiarNombreArchivoWin(
                    (rangoAn && rangoAn !== '-') ? `${fila.Año_Regulatorio} (${rangoAn})` : `${fila.Año_Regulatorio}`,
                    28
                );

                const docs = obtenerInformesDelAnio(fila);
                docs.forEach(doc => {
                    if (doc.link && doc.link.startsWith('http')) {
                        const claveUrl = `${epsFolder}|${perFolder}|${anioFolder}|${doc.link}`;
                        if (vistosUrl.has(claveUrl)) return;
                        vistosUrl.add(claveUrl);

                        const prefijo = PREFIJOS_ETAPA_DESCARGA[doc.etapa] || '99_Doc';
                        const textoSinExt = String(doc.texto || '').replace(/\.(pdf|docx?|xlsx?|zip)$/i, '');
                        const maxTexto = Math.max(20, 58 - prefijo.length - 3);
                        let nombreBase = limpiarNombreArchivoWin(`${prefijo} - ${textoSinExt}`, 58);
                        if (nombreBase.length < prefijo.length + 4) {
                            nombreBase = limpiarNombreArchivoWin(`${prefijo} - ${textoSinExt.slice(0, maxTexto)}`, 58);
                        }

                        const claveNombre = `${epsFolder}|${perFolder}|${anioFolder}|${nombreBase.toLowerCase()}`;
                        const conteo = (contadorNombres.get(claveNombre) || 0) + 1;
                        contadorNombres.set(claveNombre, conteo);
                        if (conteo > 1) {
                            const suf = `_${conteo}`;
                            nombreBase = limpiarNombreArchivoWin(nombreBase.slice(0, 58 - suf.length) + suf, 58);
                        }

                        epsSet.add(cod);
                        items.push({
                            eps: epsFolder,
                            periodo: perFolder,
                            anio: anioFolder,
                            etapa: doc.etapa || '',
                            nombre: nombreBase,
                            url: doc.link
                        });
                    } else {
                        sinLink++;
                    }
                });
            });

            return { items, totalEps: epsSet.size, totalFilas: dataFiltrada.length, sinLink };
        }

        function abrirModalDescargarInformes() {
            const resumen = recolectarInformesFiltradosParaDescarga();
            const modal = document.getElementById('modal-descargar-informes');
            if (!modal) return;

            document.getElementById('dl-stat-docs').textContent = resumen.items.length.toLocaleString('es-PE');
            document.getElementById('dl-stat-eps').textContent = resumen.totalEps.toLocaleString('es-PE');
            document.getElementById('dl-stat-sinlink').textContent = resumen.sinLink.toLocaleString('es-PE');

            const btnDescargar = document.getElementById('btn-generar-bat-informes');
            const avisoVacio = document.getElementById('dl-aviso-vacio');
            if (resumen.items.length === 0) {
                if (btnDescargar) btnDescargar.disabled = true;
                if (avisoVacio) avisoVacio.classList.remove('hidden');
            } else {
                if (btnDescargar) btnDescargar.disabled = false;
                if (avisoVacio) avisoVacio.classList.add('hidden');
            }

            const ejemploEl = document.getElementById('dl-ejemplo-ruta');
            if (ejemploEl) {
                if (resumen.items.length > 0) {
                    const ex = resumen.items[0];
                    ejemploEl.textContent = `Informes_SUNASS_Descargados\\${ex.eps}\\${ex.periodo}\\${ex.anio}\\${ex.nombre}.pdf`;
                } else {
                    ejemploEl.textContent = 'Informes_SUNASS_Descargados\\<Empresa>\\<Periodo>\\<Año>\\01_Etapa - <Documento>.pdf';
                }
            }

            modal.classList.remove('hidden');
            modal.classList.add('flex');
        }

        function cerrarModalDescargarInformes() {
            const modal = document.getElementById('modal-descargar-informes');
            if (!modal) return;
            modal.classList.add('hidden');
            modal.classList.remove('flex');
        }

        function textoUtf8ABase64(str) {
            const bytes = new TextEncoder().encode(str);
            let bin = '';
            const chunk = 0x8000;
            for (let i = 0; i < bytes.length; i += chunk) {
                bin += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
            }
            return btoa(bin);
        }

        function generarDescargadorInformesBat() {
            const resumen = recolectarInformesFiltradosParaDescarga();
            if (resumen.items.length === 0) {
                mostrarToast('No hay informes con enlace disponible en los filtros actuales.', 'warning');
                return;
            }

            const jsonB64 = textoUtf8ABase64(JSON.stringify(resumen.items));
            const fecha = new Date().toISOString().slice(0, 10).replace(/-/g, '');

            const psScript = [
                "$ErrorActionPreference = 'Continue'",
                "[Console]::OutputEncoding = [System.Text.Encoding]::UTF8",
                "$baseDir = Join-Path $env:BAT_DIR 'Informes_SUNASS_Descargados'",
                "$cookieFile = Join-Path $env:TEMP ('sunass_dl_ck_' + $PID + '.txt')",
                "$logFile = Join-Path $baseDir 'Resumen_Descarga.txt'",
                "New-Item -ItemType Directory -Force -Path $baseDir | Out-Null",
                "",
                "$b64 = $env:SUNASS_JSON_B64",
                "if (-not $b64) {",
                "    $allLines = [System.IO.File]::ReadAllLines($env:BAT_PATH, [System.Text.Encoding]::UTF8)",
                "    $idx = [Array]::IndexOf($allLines, '::JSON_B64_START')",
                "    if ($idx -ge 0) { $b64 = ($allLines[($idx+1)..($allLines.Length-1)] -join '').Trim() }",
                "}",
                "$jsonText = [System.Text.Encoding]::UTF8.GetString([System.Convert]::FromBase64String($b64))",
                "$items = $jsonText | ConvertFrom-Json",
                "if ($items -isnot [System.Array]) { $items = @($items) }",
                "$total = $items.Count",
                "",
                "Write-Host '====================================================================' -ForegroundColor Cyan",
                "Write-Host ('  DESCARGADOR AUTOMATICO DE INFORMES SUNASS (' + $total + ' documentos)') -ForegroundColor Cyan",
                "Write-Host '  - Carpetas ordenadas: Empresa / Periodo Regulatorio / Anio' -ForegroundColor Gray",
                "Write-Host '  - Si se corta el internet, se PAUSA y REANUDA automaticamente.' -ForegroundColor Gray",
                "Write-Host '====================================================================' -ForegroundColor Cyan",
                "Write-Host ''",
                "",
                "function Esperar-Internet {",
                "    Write-Host '  [PAUSADO - SIN INTERNET] Esperando reconexion (revisando cada 5 seg)...' -ForegroundColor Yellow",
                "    while ($true) {",
                "        Start-Sleep -Seconds 5",
                "        & curl.exe -sI --connect-timeout 5 --max-time 8 'https://www.microsoft.com' -o NUL 2>$null",
                "        if ($LASTEXITCODE -eq 0) {",
                "            Write-Host '  [CONEXION RESTAURADA] Reanudando descarga desde donde se quedo...' -ForegroundColor Green",
                "            break",
                "        }",
                "    }",
                "}",
                "",
                "function Normalizar-UrlDescarga([string]$u) {",
                "    if ($u -match 'sharepoint\\.com') {",
                "        if ($u -notmatch 'download=1') {",
                "            if ($u.Contains('?')) { return $u + '&download=1' } else { return $u + '?download=1' }",
                "        }",
                "        return $u",
                "    }",
                "    if ($u -match 'drive\\.google\\.com/file/d/([^/]+)') {",
                "        return 'https://drive.google.com/uc?export=download&id=' + $Matches[1]",
                "    }",
                "    return $u",
                "}",
                "",
                "function Detectar-ExtensionReal([string]$rutaArchivo, [string]$urlOrig) {",
                "    try {",
                "        $fs = [System.IO.File]::OpenRead($rutaArchivo)",
                "        $buf = New-Object byte[] 4096",
                "        $read = $fs.Read($buf, 0, $buf.Length)",
                "        $fs.Close()",
                "        if ($read -ge 4) {",
                "            if ($buf[0] -eq 0x25 -and $buf[1] -eq 0x50 -and $buf[2] -eq 0x44 -and $buf[3] -eq 0x46) { return '.pdf' }",
                "            if ($buf[0] -eq 0x50 -and $buf[1] -eq 0x4B -and $buf[2] -eq 0x03 -and $buf[3] -eq 0x04) {",
                "                $sample = [System.Text.Encoding]::ASCII.GetString($buf, 0, $read)",
                "                if ($sample -match 'xl/' -or $urlOrig -match '\\.xlsx') { return '.xlsx' }",
                "                if ($sample -match 'word/' -or $urlOrig -match '\\.docx') { return '.docx' }",
                "                try {",
                "                    Add-Type -AssemblyName System.IO.Compression.FileSystem -ErrorAction SilentlyContinue",
                "                    $z = [System.IO.Compression.ZipFile]::OpenRead($rutaArchivo)",
                "                    $names = $z.Entries | ForEach-Object { $_.FullName }",
                "                    $z.Dispose()",
                "                    if ($names -match '^xl/') { return '.xlsx' }",
                "                    if ($names -match '^word/') { return '.docx' }",
                "                } catch {}",
                "                return '.zip'",
                "            }",
                "            if ($buf[0] -eq 0xD0 -and $buf[1] -eq 0xCF -and $buf[2] -eq 0x11 -and $buf[3] -eq 0xE0) {",
                "                if ($urlOrig -match '\\.xls') { return '.xls' }",
                "                return '.doc'",
                "            }",
                "        }",
                "    } catch {}",
                "    return '.pdf'",
                "}",
                "",
                "$extsConocidas = @('.pdf', '.docx', '.xlsx', '.zip', '.doc', '.xls')",
                "$descargados = 0; $existentes = 0; $requierenRevision = @()",
                "$inicioDl = Get-Date",
                "$i = 0",
                "foreach ($it in $items) {",
                "    $i++",
                "    $pct = [Math]::Round(($i - 1) * 100 / $total)",
                "    $etaTxt = ''",
                "    if ($descargados -gt 0) {",
                "        $elapsed = ((Get-Date) - $inicioDl).TotalSeconds",
                "        $restantes = $total - ($i - 1)",
                "        $etaSeg = [Math]::Max(0, [Math]::Round(($elapsed / ($i - 1)) * $restantes))",
                "        $tsEta = [TimeSpan]::FromSeconds($etaSeg)",
                "        $etaTxt = ' | ETA ' + $tsEta.ToString('mm\\:ss')",
                "    }",
                "    $prefijoProg = '[' + $i + '/' + $total + ' | ' + $pct + '%' + $etaTxt + '] '",
                "    $cleanEps  = ($it.eps     -replace '[.\\s]+$', '')",
                "    $cleanPer  = ($it.periodo -replace '[.\\s]+$', '')",
                "    $cleanAnio = ($it.anio    -replace '[.\\s]+$', '')",
                "    $cleanNom  = ($it.nombre  -replace '[.\\s]+$', '')",
                "    $destDir = Join-Path (Join-Path (Join-Path $baseDir $cleanEps) $cleanPer) $cleanAnio",
                "    New-Item -ItemType Directory -Force -Path $destDir | Out-Null",
                "    $destBase = Join-Path $destDir $cleanNom",
                "    $partFile = $destBase + '.part'",
                "",
                "    $yaExistePath = $null",
                "    foreach ($extTry in $extsConocidas) {",
                "        $cand = $destBase + $extTry",
                "        if ((Test-Path -LiteralPath $cand) -and ((Get-Item -LiteralPath $cand).Length -gt 1024)) {",
                "            $yaExistePath = $cand; break",
                "        }",
                "    }",
                "    if ($yaExistePath) {",
                "        $existentes++",
                "        Write-Host ($prefijoProg + '[YA EXISTE] ' + $cleanEps + ' / ' + [System.IO.Path]::GetFileName($yaExistePath)) -ForegroundColor DarkGray",
                "        continue",
                "    }",
                "",
                "    $dlUrl = Normalizar-UrlDescarga $it.url",
                "    Write-Host ($prefijoProg + 'Descargando: ' + $cleanEps + ' > ' + $cleanPer + ' > ' + $cleanAnio + ' > ' + $cleanNom) -ForegroundColor White",
                "",
                "    $completado = $false",
                "    $intentosRed = 0",
                "    while (-not $completado) {",
                "        $resumeArgs = @('-sS', '-L', '-c', $cookieFile, '-b', $cookieFile, '-A', 'Mozilla/5.0 (Windows NT 10.0; Win64; x64)', '--connect-timeout', '20', '--max-time', '300')",
                "        if ((Test-Path -LiteralPath $partFile) -and ((Get-Item -LiteralPath $partFile).Length -gt 0)) {",
                "            $resumeArgs += @('-C', '-')",
                "        }",
                "        $resumeArgs += @('-o', $partFile, $dlUrl)",
                "        & curl.exe @resumeArgs 2>$null",
                "        $code = $LASTEXITCODE",
                "",
                "        # Codigos de error de red / corte de internet en curl",
                "        if ($code -in @(6, 7, 18, 28, 35, 52, 55, 56)) {",
                "            Esperar-Internet",
                "            continue",
                "        }",
                "        # Si -C - fallo porque el servidor no soporta Range (codigo 33), reintentar archivo limpio",
                "        if ($code -eq 33) {",
                "            if (Test-Path -LiteralPath $partFile) { Remove-Item -LiteralPath $partFile -Force -ErrorAction SilentlyContinue }",
                "            continue",
                "        }",
                "        if ($code -ne 0) {",
                "            $intentosRed++",
                "            if ($intentosRed -lt 2) { Start-Sleep -Seconds 3; continue }",
                "            if (Test-Path -LiteralPath $partFile) { Remove-Item -LiteralPath $partFile -Force -ErrorAction SilentlyContinue }",
                "            $requierenRevision += ($cleanEps + ' | ' + $cleanPer + ' | ' + $cleanAnio + ' | ' + $cleanNom + ' -> ' + $it.url + ' (Error curl ' + $code + ')')",
                "            Write-Host '  [OMITIDO] Error al descargar (registrado en Resumen_Descarga.txt)' -ForegroundColor Red",
                "            $completado = $true",
                "            continue",
                "        }",
                "",
                "        # Validar que el archivo no sea una pagina HTML de login o error",
                "        if ((Test-Path -LiteralPath $partFile) -and ((Get-Item -LiteralPath $partFile).Length -gt 200)) {",
                "            $bytes = [System.IO.File]::ReadAllBytes($partFile)",
                "            $headLen = [Math]::Min(64, $bytes.Length)",
                "            $headStr = [System.Text.Encoding]::ASCII.GetString($bytes, 0, $headLen).TrimStart()",
                "            if ($headStr -match '^(<!DOCTYPE|<html|<HTML)') {",
                "                Remove-Item -LiteralPath $partFile -Force -ErrorAction SilentlyContinue",
                "                $requierenRevision += ($cleanEps + ' | ' + $cleanPer + ' | ' + $cleanAnio + ' | ' + $cleanNom + ' -> ' + $it.url + ' (Requiere login o enlace no publico)')",
                "                Write-Host '  [REQUIERE LOGIN] Enlace privado en SharePoint/Drive (anotado en Resumen_Descarga.txt)' -ForegroundColor Yellow",
                "            } else {",
                "                $extReal = Detectar-ExtensionReal $partFile $it.url",
                "                $destFinal = $destBase + $extReal",
                "                Move-Item -LiteralPath $partFile -Destination $destFinal -Force",
                "                $descargados++",
                "                $kb = [Math]::Round((Get-Item -LiteralPath $destFinal).Length / 1024, 1)",
                "                Write-Host ('  [OK] Guardado como ' + $extReal + ' (' + $kb + ' KB)') -ForegroundColor Green",
                "            }",
                "        } else {",
                "            if (Test-Path -LiteralPath $partFile) { Remove-Item -LiteralPath $partFile -Force -ErrorAction SilentlyContinue }",
                "            $requierenRevision += ($cleanEps + ' | ' + $cleanPer + ' | ' + $cleanAnio + ' | ' + $cleanNom + ' -> ' + $it.url + ' (Archivo vacio)')",
                "            Write-Host '  [VACIO] Registrado en Resumen_Descarga.txt' -ForegroundColor Yellow",
                "        }",
                "        $completado = $true",
                "    }",
                "}",
                "",
                "if (Test-Path $cookieFile) { Remove-Item $cookieFile -Force -ErrorAction SilentlyContinue }",
                "$resumenTxt = @(",
                "    'RESUMEN DE DESCARGA DE INFORMES SUNASS - ' + (Get-Date -Format 'dd/MM/yyyy HH:mm'),",
                "    'Total documentos en lista: ' + $total,",
                "    'Descargados nuevos:        ' + $descargados,",
                "    'Ya existentes (omitidos):  ' + $existentes,",
                "    'Requieren revision/login:  ' + $requierenRevision.Count,",
                "    ''",
                ") + $requierenRevision",
                "[System.IO.File]::WriteAllLines($logFile, $resumenTxt, [System.Text.Encoding]::UTF8)",
                "",
                "Write-Host ''",
                "Write-Host '====================================================================' -ForegroundColor Green",
                "Write-Host ('  FINALIZADO: ' + $descargados + ' descargados | ' + $existentes + ' ya existentes | ' + $requierenRevision.Count + ' por revisar') -ForegroundColor Green",
                "Write-Host ('  Carpeta: ' + $baseDir) -ForegroundColor Cyan",
                "Write-Host '====================================================================' -ForegroundColor Green",
                "Start-Process explorer.exe $baseDir"
            ].join("\r\n");

            const batContent = [
                "@echo off",
                "chcp 65001 >nul",
                "title Descargador Automatico de Informes SUNASS",
                "set \"BAT_PATH=%~f0\"",
                "set \"BAT_DIR=%~dp0\"",
                "powershell -NoProfile -ExecutionPolicy Bypass -Command \"$lines=[IO.File]::ReadAllLines($env:BAT_PATH,[Text.Encoding]::UTF8); $s=[Array]::IndexOf($lines,'::PS_START'); $e=[Array]::IndexOf($lines,'::JSON_B64_START'); $code=($lines[($s+1)..($e-1)] -join [Environment]::NewLine); Invoke-Expression $code\"",
                "echo.",
                "pause",
                "exit /b",
                "::PS_START",
                psScript,
                "::JSON_B64_START",
                jsonB64
            ].join("\r\n");

            const blob = new Blob([batContent], { type: 'application/octet-stream' });
            const url = URL.createObjectURL(blob);
            const a = document.createElement('a');
            a.href = url;
            a.download = `Descargar_Informes_SUNASS_${fecha}.bat`;
            document.body.appendChild(a);
            a.click();
            document.body.removeChild(a);
            setTimeout(() => URL.revokeObjectURL(url), 1000);
            if (typeof mostrarToast === 'function') {
                mostrarToast(`Descargador (.bat) generado con ${resumen.items.length} informes.`, 'success');
            }
        }

