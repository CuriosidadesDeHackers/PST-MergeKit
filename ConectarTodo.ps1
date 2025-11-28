# 1. CONFIGURACIÓN
$RutaRaiz = "C:\Users\$env:USERNAME\Desktop\Correos"
# Cambiamos el nombre real de la empresa por uno genérico
$NombreCarpetaDestino = "CORREOS_UNIFICADOS"

# Iniciar Outlook
Write-Host "Iniciando Outlook..." -ForegroundColor Yellow
$outlook = New-Object -ComObject Outlook.Application
$namespace = $outlook.GetNamespace("MAPI")

# 2. CREAR O UBICAR LA CARPETA MAESTRA ÚNICA
Write-Host "Verificando carpeta destino '$NombreCarpetaDestino'..." -ForegroundColor Yellow
try {
    $cuentaPrincipal = $namespace.DefaultStore.GetRootFolder()
    try {
        $carpetaTubacex = $cuentaPrincipal.Folders.Item($NombreCarpetaDestino)
        Write-Host "Carpeta destino encontrada. Se añadirán items aquí." -ForegroundColor Cyan
    }
    catch {
        $carpetaTubacex = $cuentaPrincipal.Folders.Add($NombreCarpetaDestino)
        Write-Host "Carpeta '$NombreCarpetaDestino' creada exitosamente." -ForegroundColor Green
    }
}
catch {
    Write-Host "Error crítico: No se pudo acceder a la cuenta principal. ¿Outlook está abierto?" -ForegroundColor Red
    Exit
}

# --- PREPARACIÓN PARA DEDUPLICACIÓN ---
# Usaremos una tabla Hash para recordar qué correos ya hemos copiado.
# La "Firma" única será: Asunto + FechaEnvio + Remitente
$Global:HashLog = @{}
$Global:DuplicadosCount = 0
$Global:CopiadosCount = 0

# Función para generar una firma única de un correo
function Get-MailSignature($item) {
    try {
        # Usamos Asunto y Fecha como identificador único
        # (Si dos correos tienen mismo asunto y segundo exacto de envío, son el mismo)
        return ($item.Subject + $item.SentOn.ToString() + $item.SenderName)
    } catch {
        return $null
    }
}

# Función Recursiva para procesar carpetas y subcarpetas
function Procesar-Carpeta($carpetaOrigen, $carpetaDestino) {
    # 1. Procesar items de esta carpeta
    $items = $carpetaOrigen.Items
    
    foreach ($item in $items) {
        # Verificar si es un Correo (Clase 43) o similar, ignorar carpetas u objetos raros
        if ($item.Class -eq 43) { 
            $firma = Get-MailSignature $item
            
            if ($firma -ne $null) {
                # ¿Ya existe esta firma en nuestro registro?
                if ($Global:HashLog.ContainsKey($firma)) {
                    $Global:DuplicadosCount++
                    # Write-Host "Duplicado detectado (Saltando): $($item.Subject)" -ForegroundColor DarkGray
                }
                else {
                    # No es duplicado: Copiar y Registrar
                    try {
                        $item.Copy().Move($carpetaDestino) | Out-Null
                        $Global:HashLog.Add($firma, $true)
                        $Global:CopiadosCount++
                        if ($Global:CopiadosCount % 50 -eq 0) { Write-Host "Copiados: $Global:CopiadosCount..." -ForegroundColor Green }
                    }
                    catch {
                        Write-Host "Error copiando item: $($item.Subject)" -ForegroundColor Red
                    }
                }
            }
        }
    }

    # 2. Procesar subcarpetas recursivamente
    foreach ($subcarpeta in $carpetaOrigen.Folders) {
        Procesar-Carpeta $subcarpeta $carpetaDestino
    }
}

# 3. BUSCAR, CONECTAR E IMPORTAR
Write-Host "Escaneando archivos PST en $RutaRaiz ..." -ForegroundColor Yellow
$archivosPST = Get-ChildItem -Path $RutaRaiz -Filter *.pst -Recurse

Write-Host "Se encontraron $($archivosPST.Count) archivos. Iniciando importación y limpieza..." -ForegroundColor Cyan

foreach ($archivo in $archivosPST) {
    try {
        # A. CONECTAR
        $namespace.AddStore($archivo.FullName)
        
        # Obtener referencia al Store recién conectado
        $store = $namespace.Stores | Where-Object { $_.FilePath -eq $archivo.FullName } | Select-Object -First 1
        
        if ($store) {
            $rootPST = $store.GetRootFolder()
            Write-Host "---------------------------------------------------"
            Write-Host "Procesando PST: $($rootPST.Name)" -ForegroundColor White
            
            # B. IMPORTAR (Moverse por todas las carpetas del PST y copiar a TUBACEX)
            Procesar-Carpeta $rootPST $carpetaTubacex
        }
    }
    catch {
        Write-Host "Error al procesar archivo: $($archivo.Name)" -ForegroundColor Red
    }
}

Write-Host "---------------------------------------------------"
Write-Host "RESUMEN FINAL:" -ForegroundColor Yellow
Write-Host "Total Copiados (Únicos): $Global:CopiadosCount" -ForegroundColor Green
Write-Host "Total Duplicados (Ignorados): $Global:DuplicadosCount" -ForegroundColor Magenta
Write-Host "Todos los correos únicos están ahora en la carpeta: $NombreCarpetaDestino" -ForegroundColor Cyan
Write-Host "---------------------------------------------------"