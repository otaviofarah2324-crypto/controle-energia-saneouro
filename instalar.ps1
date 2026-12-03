# Script de Instalação Local e Deploy GitHub - Controle de Energia SANEOURO
# Executar no PowerShell dentro de C:\Users\otavi\Downloads\pasta

$ErrorActionPreference = "Stop"

Write-Host "=== 1. Verificando estrutura dos arquivos ===" -ForegroundColor Cyan
if (-not (Test-Path "app.py") -or -not (Test-Path "requirements.txt") -or -not (Test-Path "rg\extract.py")) {
    Write-Error "Arquivos app.py, requirements.txt ou pasta rg\ nao encontrados na pasta atual. Extraia o ZIP diretamente aqui."
}

Write-Host "=== 2. Instalando/atualizando dependencias Python ===" -ForegroundColor Cyan
python -m pip install --upgrade pip
python -m pip install -r requirements.txt

Write-Host "=== 3. Validando modulos ===" -ForegroundColor Cyan
python -c "import rg.config, rg.extract, rg.planilha; print('Modulos carregados com sucesso! UCs mapeadas:', len(rg.config.UC_PARA_UNIDADE))"

Write-Host "=== 4. Sincronizando com GitHub (controle-energia-saneouro) ===" -ForegroundColor Cyan
if (-not (Test-Path ".git")) {
    git init
    git branch -M main
    git remote add origin https://github.com/otaviofarah2324-crypto/controle-energia-saneouro.git
}

git add .
$status = git status --porcelain
if ($status) {
    git commit -m "Atualiza leitor em lote: base UCs antigas + Alupar/ACE somente valor + OCR"
}
git push -u origin main --force

Write-Host ""
Write-Host "Concluido! Para rodar localmente agora, execute:" -ForegroundColor Green
Write-Host "  streamlit run app.py" -ForegroundColor Yellow
Write-Host "No Streamlit Cloud, clique em 'Reboot app' caso o deploy nao reinicie sozinho." -ForegroundColor Green
