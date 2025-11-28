# 1. CONFIGURACIÓN
# Usamos $env:USERNAME para que funcione en cualquier ordenador sin revelar tu nombre
$RutaRaiz = "C:\Users\$env:USERNAME\Desktop\Correos"

# Iniciar Outlook
Write-Host "Conectando con Outlook..." -ForegroundColor Yellow
try {
    $outlook = New-Object -ComObject Outlook.Application
    $namespace = $outlook.GetNamespace("MAPI")
} catch {
    Write-Host "Error: No se pudo conectar con Outlook. Asegúrate de que esté abierto." -ForegroundColor Red
    Exit
}

Write-Host "Buscando archivos PST conectados que vengan de: $RutaRaiz" -ForegroundColor Cyan

# Obtenemos todos los almacenes (Stores) conectados actualmente
# Usamos un bucle for invertido o una lista separada porque modificar la lista mientras la recorres suele dar error
$stores = $namespace.Stores | Where-Object { $_.FilePath -ne $null -and $_.FilePath.StartsWith($RutaRaiz) }

$contador = 0

if ($stores) {
    foreach ($store in $stores) {
        try {
            $nombre = $store.DisplayName
            $ruta = $store.FilePath
            
            # DESCONECTAR (Cerrar) el PST de Outlook
            $outlook.Session.RemoveStore($store.GetRootFolder())
            
            Write-Host "Desconectado: $nombre" -ForegroundColor Green
            $contador++
        }
        catch {
            Write-Host "No se pudo desconectar: $($store.DisplayName). Cierra Outlook y reintenta." -ForegroundColor Red
        }
    }
}

Write-Host "---------------------------------------------------"
if ($contador -eq 0) {
    Write-Host "No se encontraron PSTs de esa carpeta para desconectar." -ForegroundColor White
} else {
    Write-Host "LIMPIEZA COMPLETADA: Se quitaron $contador archivos de la vista." -ForegroundColor Yellow
}
Write-Host "---------------------------------------------------"