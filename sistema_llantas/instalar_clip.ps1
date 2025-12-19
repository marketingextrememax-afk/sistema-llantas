Write-Host "============================================================" -ForegroundColor Cyan
Write-Host "   INSTALACIÓN DE CLIP PARA ANÁLISIS VISUAL" -ForegroundColor Cyan
Write-Host "============================================================" -ForegroundColor Cyan
Write-Host ""

Write-Host "[*] Instalando dependencias básicas..." -ForegroundColor Yellow
pip install torch torchvision --index-url https://download.pytorch.org/whl/cpu

Write-Host ""
Write-Host "[*] Instalando CLIP..." -ForegroundColor Yellow
pip install git+https://github.com/openai/CLIP.git

Write-Host ""
Write-Host "[*] Instalando otras dependencias..." -ForegroundColor Yellow
pip install pandas numpy Pillow scikit-learn transformers sentencepiece

Write-Host ""
Write-Host "[✓] Instalación completada!" -ForegroundColor Green
Write-Host ""
Write-Host "Nota: Si tienes GPU NVIDIA, puedes instalar PyTorch con CUDA:" -ForegroundColor Yellow
Write-Host "  pip install torch torchvision --index-url https://download.pytorch.org/whl/cu118" -ForegroundColor Cyan
Write-Host ""

