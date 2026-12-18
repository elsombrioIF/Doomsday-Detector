# ModulosExtra.ps1 - [13] Visor de Borrados, [14] Estado CMD/PowerShell
# Se carga desde el script principal con: . "$PSScriptRoot\ModulosExtra.ps1"

function New-TablaBorrados([string[]]$cols) {
    $t = New-Object System.Data.DataTable
    [void]$t.Columns.Add('Fecha', [datetime])
    foreach ($c in $cols) { [void]$t.Columns.Add($c) }
    return ,$t
}

function Get-PapeleraBorrados {
    $t = New-TablaBorrados 'Nombre original','Nombre en papelera','Ruta original','Tamano (bytes)','Modificado','Extension cambiada','RutaR'
    foreach ($d in Get-PSDrive -PSProvider FileSystem) {
        $bin = Join-Path $d.Root '$Recycle.Bin'
        if (-not (Test-Path -LiteralPath $bin)) { continue }
        foreach ($sid in Get-ChildItem -LiteralPath $bin -Directory -Force -ErrorAction SilentlyContinue) {
            foreach ($i in Get-ChildItem -LiteralPath $sid.FullName -Filter '$I*' -Force -ErrorAction SilentlyContinue) {
                try {
                    $b = [IO.File]::ReadAllBytes($i.FullName)
                    $ver = [BitConverter]::ToInt64($b,0)
                    $size = [BitConverter]::ToInt64($b,8)
                    $fecha = [DateTime]::FromFileTime([BitConverter]::ToInt64($b,16))
                    $ini = if ($ver -ge 2) { 28 } else { 24 }
                    $ruta = [Text.Encoding]::Unicode.GetString($b, $ini, $b.Length - $ini).Split([char]0)[0]
                    $rName = '$R' + $i.Name.Substring(2)
                    $rPath = Join-Path $sid.FullName $rName
                    $r = Get-Item -LiteralPath $rPath -Force -ErrorAction SilentlyContinue
                    $mod = 'No detectado'
                    if (-not $r) { $mod = 'Contenido no disponible' }
                    elseif (-not $r.PSIsContainer -and $r.Length -ne $size) { $mod = 'SI (tamano distinto)' }
                    elseif ($r.LastWriteTime -gt $fecha.AddSeconds(2)) { $mod = 'SI (editado despues de borrar)' }
                    $ext = if ([IO.Path]::GetExtension($ruta) -ne [IO.Path]::GetExtension($rName)) { 'SI' } else { 'No' }
                    [void]$t.Rows.Add($fecha, [IO.Path]::GetFileName($ruta), $rName, $ruta, $size, $mod, $ext, $rPath)
                } catch { }
            }
        }
    }
    return ,$t
}

function Get-HistorialNTFS([string]$unidad) {
    $t = New-TablaBorrados 'Evento','Nombre original','Nombre del archivo'
    $previos = @{}; $origen = @{}
    foreach ($linea in (fsutil usn readjournal $unidad csv)) {
        if ($linea -notmatch ',0x([0-9a-fA-F]{8}),') { continue }
        $flags = [Convert]::ToUInt32($matches[1],16)
        if (-not ($flags -band 0x3200)) { continue }
        $e = $linea | ConvertFrom-Csv -Header Usn,Nombre,Len,Num,Razon,Fecha,AttrNum,Attr,FileID,Padre
        $f = [datetime]::MinValue
        $fecha = if ([datetime]::TryParse($e.Fecha, [ref]$f)) { $f } else { [DBNull]::Value }
        $id = $e.FileID
        if ($flags -band 0x1000) { $previos[$id] = $e.Nombre }
        if (($flags -band 0x2000) -and ($flags -band 0x80000000) -and $previos[$id]) {
            $ev = 'Renombrado'
            if ($e.Nombre -like '$R*') { $ev = 'Enviado a papelera'; $origen[$id] = $previos[$id] }
            [void]$t.Rows.Add($fecha, $ev, $previos[$id], $e.Nombre)
        }
        if (($flags -band 0x200) -and $e.Nombre -notlike '$I*') {
            $ev = 'Borrado definitivo'; $orig = $e.Nombre
            if ($e.Nombre -like '$R*') {
                $ev = 'Borrado desde la papelera'
                $orig = if ($origen[$id]) { $origen[$id] } else { '(no registrado)' }
            }
            [void]$t.Rows.Add($fecha, $ev, $orig, $e.Nombre)
        }
    }
    return ,$t
}

function Start-VisorBorrados {
    Show-Header "VISOR DE ARCHIVOS BORRADOS"
    if (-not (Test-Administrator)) { Write-Host "     [!] Se requiere Administrador."; Pause-Scanner; return }
    Write-Host "     Abriendo ventana del visor..." -ForegroundColor Cyan
    try {
        Add-Type -AssemblyName System.Windows.Forms, System.Drawing
        [System.Windows.Forms.Application]::EnableVisualStyles()
        $negro = [Drawing.Color]::FromArgb(14,17,23); $panel = [Drawing.Color]::FromArgb(24,30,42)
        $azul = [Drawing.Color]::FromArgb(30,110,220); $texto = [Drawing.Color]::White

        $form = New-Object Windows.Forms.Form -Property @{ Text='Visor de archivos borrados'; Width=1200; Height=650; StartPosition='CenterScreen'; BackColor=$negro; ForeColor=$texto }
        $tabs = New-Object Windows.Forms.TabControl -Property @{ Dock='Fill' }
        $barra = New-Object Windows.Forms.FlowLayoutPanel -Property @{ Dock='Top'; Height=46; BackColor=$panel; Padding='6,6,6,6' }
        $estado = New-Object Windows.Forms.Label -Property @{ Dock='Bottom'; Height=26; TextAlign='MiddleLeft'; BackColor=$panel }

        $nuevoGrid = {
            param($titulo)
            $p = New-Object Windows.Forms.TabPage -Property @{ Text=$titulo; BackColor=$negro }
            $g = New-Object Windows.Forms.DataGridView -Property @{ Dock='Fill'; ReadOnly=$true; AllowUserToAddRows=$false; SelectionMode='FullRowSelect'; AutoSizeColumnsMode='Fill'; RowHeadersVisible=$false; BackgroundColor=$negro; EnableHeadersVisualStyles=$false }
            $g.DefaultCellStyle.BackColor = $panel; $g.DefaultCellStyle.ForeColor = $texto
            $g.DefaultCellStyle.SelectionBackColor = $azul
            $g.ColumnHeadersDefaultCellStyle.BackColor = $azul; $g.ColumnHeadersDefaultCellStyle.ForeColor = $texto
            $p.Controls.Add($g); $tabs.TabPages.Add($p)
            return $g
        }
        $gPap = & $nuevoGrid 'En la papelera (recuperables)'
        $gHis = & $nuevoGrid 'Historial: definitivos y renombrados'

        $unidades = New-Object Windows.Forms.ComboBox -Property @{ DropDownStyle='DropDownList'; Width=55 }
        Get-PSDrive -PSProvider FileSystem | ForEach-Object { [void]$unidades.Items.Add("$($_.Name):") }
        $unidades.SelectedItem = $env:SystemDrive
        $periodo = New-Object Windows.Forms.ComboBox -Property @{ DropDownStyle='DropDownList'; Width=130 }
        [void]$periodo.Items.AddRange(@('Todo el tiempo','Ultimas 24 horas','Hoy','Ultimos 7 dias','Ultimos 30 dias'))
        $periodo.SelectedIndex = 0
        $orden = New-Object Windows.Forms.ComboBox -Property @{ DropDownStyle='DropDownList'; Width=150 }
        [void]$orden.Items.AddRange(@('Mas reciente primero','Mas antiguo primero'))
        $orden.SelectedIndex = 0
        $buscar = New-Object Windows.Forms.TextBox -Property @{ Width=150 }

        $aplicar = {
            $g = if ($tabs.SelectedIndex -eq 0) { $gPap } else { $gHis }
            if (-not $g.DataSource) { return }
            $f = @()
            $q = $buscar.Text -replace "[\[\]\*%']", ''
            if ($q) { $f += "[Nombre original] LIKE '%$q%'" }
            $desde = switch ($periodo.SelectedIndex) { 1 { (Get-Date).AddHours(-24) } 2 { (Get-Date).Date } 3 { (Get-Date).AddDays(-7) } 4 { (Get-Date).AddDays(-30) } default { $null } }
            if ($desde) { $f += "Fecha >= #" + $desde.ToString('MM/dd/yyyy HH:mm:ss', [Globalization.CultureInfo]::InvariantCulture) + "#" }
            $v = $g.DataSource.DefaultView
            $v.RowFilter = $f -join ' AND '
            $v.Sort = if ($orden.SelectedIndex -eq 0) { 'Fecha DESC' } else { 'Fecha ASC' }
            $estado.Text = "$($g.Rows.Count) registros"
        }.GetNewClosure()

        $btn = { param($txt, $accion) $b = New-Object Windows.Forms.Button -Property @{ Text=$txt; AutoSize=$true; Height=30; FlatStyle='Flat'; BackColor=$azul }; $b.Add_Click($accion); $barra.Controls.Add($b) }
        $barra.Controls.Add($unidades)

        & $btn 'Analizar' ({
            $form.Cursor = 'WaitCursor'; $estado.Text = 'Analizando...'; $form.Refresh()
            $g = if ($tabs.SelectedIndex -eq 0) { $gPap } else { $gHis }
            $g.DataSource = if ($tabs.SelectedIndex -eq 0) { Get-PapeleraBorrados } else { Get-HistorialNTFS $unidades.SelectedItem }
            if ($g.Columns['RutaR']) { $g.Columns['RutaR'].Visible = $false }
            $g.Columns['Fecha'].DefaultCellStyle.Format = 'yyyy-MM-dd HH:mm:ss'
            & $aplicar
            $form.Cursor = 'Default'
        }.GetNewClosure())

        & $btn 'Recuperar' ({
            $g = if ($tabs.SelectedIndex -eq 0) { $gPap } else { $gHis }
            if ($g.SelectedRows.Count -eq 0) { $estado.Text = 'Selecciona al menos una fila'; return }
            $dlg = New-Object Windows.Forms.FolderBrowserDialog -Property @{ Description='Elige donde guardar (mejor en OTRA unidad)' }
            if ($dlg.ShowDialog() -ne 'OK') { return }
            if ($tabs.SelectedIndex -eq 0) {
                $ok = 0
                foreach ($f in $g.SelectedRows) {
                    $nombre = [string]$f.Cells['Nombre original'].Value
                    $dest = Join-Path $dlg.SelectedPath $nombre
                    if (Test-Path -LiteralPath $dest) { $dest = Join-Path $dlg.SelectedPath ("{0}_{1}" -f [guid]::NewGuid().ToString().Substring(0,6), $nombre) }
                    try { Copy-Item -LiteralPath $f.Cells['RutaR'].Value -Destination $dest -Recurse -ErrorAction Stop; $ok++ } catch { }
                }
                $estado.Text = "Recuperados: $ok de $($g.SelectedRows.Count)"
            } else {
                if (-not (Get-Command winfr -ErrorAction SilentlyContinue)) { [void][Windows.Forms.MessageBox]::Show('Instala "Windows File Recovery" desde Microsoft Store.'); return }
                $src = [string]$unidades.SelectedItem
                if ($src -eq [IO.Path]::GetPathRoot($dlg.SelectedPath).TrimEnd('\')) { [void][Windows.Forms.MessageBox]::Show('El destino debe estar en otra unidad.'); return }
                $nombre = [string]$g.SelectedRows[0].Cells['Nombre original'].Value
                if ($nombre -eq '(no registrado)') { $estado.Text = 'Sin nombre original para buscar'; return }
                Start-Process cmd -ArgumentList "/k winfr $src `"$($dlg.SelectedPath.TrimEnd('\'))`" /extensive /n `"*$nombre*`""
            }
        }.GetNewClosure())

        & $btn 'Exportar CSV' ({
            $g = if ($tabs.SelectedIndex -eq 0) { $gPap } else { $gHis }
            if (-not $g.DataSource) { return }
            $s = New-Object Windows.Forms.SaveFileDialog -Property @{ Filter='CSV|*.csv'; FileName='borrados.csv' }
            if ($s.ShowDialog() -eq 'OK') { $g.DataSource.DefaultView.ToTable() | Select-Object * -ExcludeProperty RowError,RowState,Table,ItemArray,HasErrors | Export-Csv $s.FileName -NoTypeInformation -Encoding UTF8 }
        }.GetNewClosure())

        foreach ($par in @(@('Periodo:',$periodo), @('Orden:',$orden), @('Buscar:',$buscar))) {
            $barra.Controls.Add((New-Object Windows.Forms.Label -Property @{ Text=$par[0]; AutoSize=$true; Margin='10,8,0,0' }))
            $barra.Controls.Add($par[1])
        }
        $periodo.Add_SelectedIndexChanged($aplicar); $orden.Add_SelectedIndexChanged($aplicar)
        $buscar.Add_TextChanged($aplicar); $tabs.Add_SelectedIndexChanged($aplicar)

        $form.Controls.AddRange(@($tabs, $barra, $estado))
        [void]$form.ShowDialog()
    } catch { Write-Host "     [!] Error: $($_.Exception.Message)" -ForegroundColor Red; Pause-Scanner }
}

# ---------------- [14] ESTADO CMD / POWERSHELL ----------------
function Get-ValorPolitica($ruta, $nombre) {
    try { (Get-ItemProperty -Path $ruta -Name $nombre -ErrorAction Stop).$nombre } catch { $null }
}

function Test-ConsolaViva([string]$exe, [string]$argumentos) {
    try {
        $psi = New-Object System.Diagnostics.ProcessStartInfo
        $psi.FileName = $exe; $psi.Arguments = $argumentos
        $psi.RedirectStandardOutput = $true; $psi.RedirectStandardError = $true
        $psi.UseShellExecute = $false; $psi.CreateNoWindow = $true
        $p = [System.Diagnostics.Process]::Start($psi)
        if (-not $p.WaitForExit(6000)) { try { $p.Kill() } catch { }; return @{ Ok=$false; Det='No respondio en 6 segundos' } }
        $o = ($p.StandardOutput.ReadToEnd() + $p.StandardError.ReadToEnd()).Trim()
        if ($o -match 'SOMBRIO_OK') { return @{ Ok=$true; Det='Ejecuto el comando de prueba' } }
        return @{ Ok=$false; Det="Salida: $o" }
    } catch { return @{ Ok=$false; Det="No se pudo iniciar: $($_.Exception.Message)" } }
}

function Start-EstadoConsolas {
    Show-Header "ESTADO DE CMD Y POWERSHELL"
    Write-Host "     Comprobando..." -ForegroundColor Cyan
    try {
        Add-Type -AssemblyName System.Windows.Forms, System.Drawing
        [System.Windows.Forms.Application]::EnableVisualStyles()
        $filas = [System.Collections.Generic.List[object]]::new()

        $cmdExe = "$env:SystemRoot\System32\cmd.exe"
        $psExe  = "$env:SystemRoot\System32\WindowsPowerShell\v1.0\powershell.exe"
        $filas.Add(@('cmd.exe existe', $(if (Test-Path $cmdExe) {'ACTIVO'} else {'BLOQUEADO'}), $cmdExe))
        $filas.Add(@('powershell.exe existe', $(if (Test-Path $psExe) {'ACTIVO'} else {'BLOQUEADO'}), $psExe))

        $dc = Get-ValorPolitica 'HKCU:\Software\Policies\Microsoft\Windows\System' 'DisableCMD'
        if ($null -eq $dc) { $dc = Get-ValorPolitica 'HKLM:\Software\Policies\Microsoft\Windows\System' 'DisableCMD' }
        switch ($dc) {
            1 { $filas.Add(@('Politica DisableCMD', 'BLOQUEADO', 'DisableCMD=1: CMD y archivos .bat bloqueados')) }
            2 { $filas.Add(@('Politica DisableCMD', 'ADVERTENCIA', 'DisableCMD=2: consola bloqueada, .bat permitidos')) }
            default { $filas.Add(@('Politica DisableCMD', 'ACTIVO', 'Sin bloqueo por directiva')) }
        }
        $rt = Get-ValorPolitica 'HKCU:\Software\Microsoft\Windows\CurrentVersion\Policies\System' 'DisableRegistryTools'
        $filas.Add(@('Herramientas de registro', $(if ($rt -ge 1) {'BLOQUEADO'} else {'ACTIVO'}), $(if ($rt -ge 1) {"DisableRegistryTools=$rt"} else {'regedit permitido'})))

        $tc = Test-ConsolaViva $cmdExe '/c echo SOMBRIO_OK'
        $filas.Add(@('PRUEBA REAL: CMD', $(if ($tc.Ok) {'ACTIVO'} else {'BLOQUEADO'}), $tc.Det))
        $tp = Test-ConsolaViva $psExe '-NoProfile -Command Write-Output SOMBRIO_OK'
        $filas.Add(@('PRUEBA REAL: PowerShell', $(if ($tp.Ok) {'ACTIVO'} else {'BLOQUEADO'}), $tp.Det))

        $lm = $ExecutionContext.SessionState.LanguageMode
        $filas.Add(@('Modo de lenguaje PowerShell', $(if ("$lm" -eq 'FullLanguage') {'ACTIVO'} else {'ADVERTENCIA'}), "$lm"))

        $efectiva = 'Restricted'
        foreach ($s in (Get-ExecutionPolicy -List)) {
            if ($s.Scope -eq 'Process') { continue }
            if ("$($s.ExecutionPolicy)" -ne 'Undefined') { $efectiva = "$($s.ExecutionPolicy)"; break }
        }
        $gpo = @(Get-ExecutionPolicy -List | Where-Object { $_.Scope -in 'MachinePolicy','UserPolicy' -and "$($_.ExecutionPolicy)" -ne 'Undefined' }).Count -gt 0
        $estEp = if ($efectiva -in 'Restricted','AllSigned') { 'ADVERTENCIA' } else { 'ACTIVO' }
        $filas.Add(@('Politica de ejecucion de scripts', $estEp, "$efectiva" + $(if ($gpo) {' (impuesta por GPO)'} else {''}) + $(if ($estEp -eq 'ADVERTENCIA') {' - scripts .ps1 bloqueados, comandos sueltos si'} else {''})))

        $ap = Get-Service AppIDSvc -ErrorAction SilentlyContinue
        $filas.Add(@('AppLocker (AppIDSvc)', $(if ($ap -and $ap.Status -eq 'Running') {'ADVERTENCIA'} else {'INFO'}), $(if ($ap) {"Servicio: $($ap.Status)"} else {'No encontrado'})))

        foreach ($n in 'cmd','powershell','pwsh','WindowsTerminal') {
            $pr = @(Get-Process -Name $n -ErrorAction SilentlyContinue)
            $filas.Add(@("Proceso $n", $(if ($pr.Count) {'ABIERTO'} else {'CERRADO'}), $(if ($pr.Count) {"$($pr.Count) abierto(s), PID: $(($pr.Id) -join ', ')"} else {'No esta en ejecucion'})))
        }

        if ($tc.Ok -and $tp.Ok) { $veredicto = 'SE PUEDEN USAR COMANDOS (CMD y PowerShell funcionan)'; $colV = 'LightGreen' }
        elseif ($tc.Ok -or $tp.Ok) { $veredicto = 'PARCIAL: solo una de las dos consolas funciona'; $colV = 'Gold' }
        else { $veredicto = 'NO SE PUEDEN USAR COMANDOS (ambas bloqueadas)'; $colV = 'Tomato' }

        $form = New-Object Windows.Forms.Form -Property @{ Text='Estado de CMD y PowerShell'; Width=900; Height=560; StartPosition='CenterScreen'; BackColor=[Drawing.Color]::FromArgb(14,17,23); ForeColor=[Drawing.Color]::White }
        $lbl = New-Object Windows.Forms.Label -Property @{ Dock='Top'; Height=50; TextAlign='MiddleCenter'; Font=(New-Object Drawing.Font('Segoe UI',14,[Drawing.FontStyle]::Bold)); Text=$veredicto; ForeColor=[Drawing.Color]::$colV; BackColor=[Drawing.Color]::FromArgb(24,30,42) }
        $g = New-Object Windows.Forms.DataGridView -Property @{ Dock='Fill'; ReadOnly=$true; AllowUserToAddRows=$false; RowHeadersVisible=$false; AutoSizeColumnsMode='Fill'; SelectionMode='FullRowSelect'; BackgroundColor=[Drawing.Color]::FromArgb(14,17,23); EnableHeadersVisualStyles=$false }
        $g.DefaultCellStyle.BackColor = [Drawing.Color]::FromArgb(24,30,42)
        $g.ColumnHeadersDefaultCellStyle.BackColor = [Drawing.Color]::FromArgb(30,110,220)
        $g.ColumnHeadersDefaultCellStyle.ForeColor = [Drawing.Color]::White
        foreach ($c in 'Comprobacion','Estado','Detalle') { [void]$g.Columns.Add($c, $c) }
        $g.Columns[0].FillWeight = 35; $g.Columns[1].FillWeight = 18; $g.Columns[2].FillWeight = 47
        $colores = @{ ACTIVO='LightGreen'; BLOQUEADO='Tomato'; ADVERTENCIA='Gold'; INFO='LightSkyBlue'; ABIERTO='Cyan'; CERRADO='Gray' }
        foreach ($f in $filas) {
            $i = $g.Rows.Add($f[0], $f[1], $f[2])
            $g.Rows[$i].DefaultCellStyle.ForeColor = [Drawing.Color]::($colores[$f[1]])
        }
        $form.Controls.AddRange(@($g, $lbl))
        [void]$form.ShowDialog()
    } catch { Write-Host "     [!] Error: $($_.Exception.Message)" -ForegroundColor Red; Pause-Scanner }
}
