# Robô CNPJ — Prospecção via WhatsApp (Porto Alegre / DDD 51)

Ferramenta em Python + Playwright para higienizar estabelecimentos da Receita Federal e realizar disparos controlados pelo WhatsApp Web (texto, 1 PDF ou 1+ imagens com legenda).

---

## 1. Pré-requisito (fazer uma única vez)

### Instalar o Python
1. Baixe o Python oficial em: https://www.python.org/downloads/
2. Na primeira tela do instalador, marque **"Add python.exe to PATH"** antes de clicar em **Install Now**.

### Se o Windows abrir a Microsoft Store ao usar `python`
1. Abra **Configurações → Aplicativos → Configurações avançadas de aplicativos → Aliases de execução de aplicativos**.
2. Desative **`python.exe`** e **`python3.exe`**.

---

## 2. Primeira configuração do ambiente (fazer uma única vez)

1. Dê um duplo clique em **`setup.bat`**.
2. Aguarde a criação do ambiente virtual (`.venv`), a instalação de `requirements.txt` (`pandas`, `openpyxl`, `playwright`) e o download do navegador Chromium do Playwright.
3. Ao finalizar com sucesso, feche a janela. Você só precisa rodar `setup.bat` novamente se trocar de computador ou atualizar dependências.

---

## 3. Uso diário com segurança

Antes de iniciar:
1. Feche o **`Contatos_CRM.xlsx`** no Excel se estiver aberto *(caso fique aberto, o SQLite continua sendo salvo e a planilha vai para o arquivo único de fallback `Contatos_CRM_pendente.xlsx`)*.
2. Na primeira execução real, escaneie o **QR Code do WhatsApp Web** na janela do navegador — a sessão fica salva localmente em `whatsapp_session/`.

Para operar o robô:
1. Dê um duplo clique em **`iniciar_robo.bat`**.
2. Na janela que abrir:
   - Confira o resumo rápido no topo (**Pendentes | Enviados | Erros** para Porto Alegre / DDD `51`).
   - Defina a **quantidade de envios** do lote (até `50`).
   - Revise a mensagem e a **Prévia formatada**.
   - *(Opcional)* Clique em **Selecionar Anexo(s)...** para anexar **1 PDF** ou **1 ou mais imagens** (`.png`, `.jpg`, `.jpeg`, `.webp`), usando o texto acima como legenda.
   - *(Opcional)* Marque **Manter janela sempre no topo** para acompanhar o status e o log enquanto o Playwright trabalha.
   - *(Recomendado antes de lotes)* Teste no campo **Teste com Número Avulso** (não altera banco, Excel nem consome a fila) ou marque **Modo Simulação (Dry-Run)**.
3. Clique em **Iniciar Disparos**.

---

## 4. Proteções embutidas

- **Foco em Porto Alegre (DDD 51):** dispara apenas para celulares válidos com 9º dígito, não duplicados, não marcados como contabilidade e pendentes (`Ja_Falou = N`), priorizando contatos com `Nome_Fantasia` preenchido.
- **Pré-validação antes de abrir o navegador:** números vazios ou fora do padrão `+55` + DDD + 9 dígitos são sinalizados e registrados como `telefone_invalido` sem perder tempo abrindo o Playwright.
- **Backup automático do banco:** antes de cada lote real, uma cópia de segurança do `Contatos_Oficiais.db` é salva em `backups/` (mantendo os 15 backups mais recentes).
- **Cadência humana e parada de emergência:** pausa aleatória entre **60s e 900s** (1 a 15 minutos) entre contatos e parada segura a qualquer momento pressionando **`ESC`**.
- **Diagnóstico específico de erros (`Erro_Detalhe`):** registra no banco e na planilha o motivo exato (`sem_whatsapp`, `timeout_midia`, `erro_legenda`, `erro_temporario`, etc.) sem marcar como enviado quando falha.
- **Pronto para Git com segurança:** o `.gitignore` bloqueia automaticamente `whatsapp_session/`, `Contatos_Oficiais.db`, `backups/`, `Contatos_CRM*.xlsx`, `PyWhatKit_DB.txt`, `.venv/` e `Dados_Receita/`.

---

## 5. Atualização da base da Receita Federal (quando necessário)

- Reprocessar os arquivos em `Dados_Receita/` preservando o histórico de envios (`UPSERT` por CNPJ):
  ```powershell
  .venv\Scripts\python.exe Scripts\processador.py
  ```
- Apenas reexportar `Contatos_CRM.xlsx` a partir do SQLite:
  ```powershell
  .venv\Scripts\python.exe Scripts\processador.py --apenas-exportar
  ```
