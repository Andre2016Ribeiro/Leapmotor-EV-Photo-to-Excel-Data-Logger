Write-Host "=== A INICIAR TESTE EM MASSA DE IMAGENS (POWERSHELL) ===" -ForegroundColor Cyan

# Procura todas as imagens .jpg na pasta atual
$imagens = Get-ChildItem -Filter *.jpg

foreach ($img in $imagens) {
    Write-Host "--------------------------------------------------" -ForegroundColor Yellow
    Write-Host "A processar imagem: $($img.Name)"
    
    # Envia o nome do ficheiro para o programa Python automaticamente
    $img.Name | python "jpg caracter reader.py"
}

Write-Host "==================================================" -ForegroundColor Green
Write-Host "Teste concluído! Verifique o seu ficheiro registo_carregamentos.xlsx." -ForegroundColor Green
