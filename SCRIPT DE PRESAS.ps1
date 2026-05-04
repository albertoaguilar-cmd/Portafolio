function Get-TimeStamp {
    
    return "[{0:MM/dd/yy} {0:HH:mm:ss}]" -f (Get-Date)
    
}

Write-Host "1 - Inicio a Borrar todo lo Anterior" -ForegroundColor Green
Write-Output "$(Get-TimeStamp) 1 - Inicio " | Out-file C:\presas\logPresas.txt -append
cd c:\presas
del *.csv
Write-Host "2 - Conecto a FTP y Bajo los CSV" -ForegroundColor Green
Write-Output "$(Get-TimeStamp) Conectar a FTP" | Out-file C:\presas\logPresas.txt -append
ftp -n -s:ftppresas.txt

del 0*.csv

Write-Host "3- quitarles las primeras 10 lineas" -ForegroundColor Green
Write-Output "$(Get-TimeStamp) 4- Procedo a Quitar las 10 lineas de cada uno" | Out-file C:\presas\logPresas.txt -append

Get-ChildItem c:\presas -Filter *.csv | ForEach-Object {
  Get-Content $_.FullName | 
    Where-Object { $_.ReadCount -eq 0 -or $_.ReadCount -ge 9 } |  
      Set-Content ($_.FullName -replace '\.csv$', '2$&')
}
Write-Output "$(Get-TimeStamp) 3 - FIN de quitar 10 lineas" | Out-file C:\presas\logPresas.txt -append

Write-Host "4- Mover a processing" -ForegroundColor Green
move *2.csv C:\Presas\Processfiles
del *.csv
cd C:\Presas\Processfiles

Write-Host "4 - Agregar Columna de Nombre Archivo" -ForegroundColor Green
Write-Output "$(Get-TimeStamp) 4 - Inicio de Agregar Columna Nombre" | Out-file C:\presas\logPresas.txt -append

Get-ChildItem *.csv | ForEach-Object {
    $CSV = Import-CSV -Path $_.FullName -Delimiter ";"
    $FileName = $_.Name

    $CSV | Select-Object *,@{N='Filename';E={$FileName}} | Export-CSV $_.FullName -NTI -Delimiter ";"
}


Write-Output "$(Get-TimeStamp) 3 - FIN de Agregar Columna Nombre" | Out-file C:\presas\logPresas.txt -append




Write-Host "6- Merge a file de trabajo" -ForegroundColor Green
Write-Output "$(Get-TimeStamp) 6 Inicio MERGE de Files" | Out-file C:\presas\logPresas.txt -append
cd C:\Presas\Processfiles
type *.csv > merged.txt
del *.csv

Write-Output "$(Get-TimeStamp) 6 Fin MERGE de Files" | Out-file C:\presas\logPresas.txt -append