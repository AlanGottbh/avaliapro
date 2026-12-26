# AvaliaPro • NBR 14.653 (Versão Beta MG/Nacional — Pronta para Rodar)

Robô de Engenharia de Avaliações (CAIXA / ABNT NBR 14.653-2) com motor econométrico em Python (`statsmodels`), leitor universal de KML do IBGE (Padrão A Censo 2022 e Padrão B QGIS/Ipatinga), consultor de PGV e integração com a API do Gemini.

## Opção 1 — Rodar Agora no Windows (1 Clique)
1. Extraia todos os arquivos deste `.zip` para uma pasta (ex.: `C:\AvaliaPro`).
2. Certifique-se de ter o **Python 3.11+** instalado (marque **"Add Python to PATH"** durante a instalação).
3. Dê um duplo clique no arquivo **`iniciar_windows.bat`**.
4. Na primeira vez ele instala automaticamente as bibliotecas (leva ~1 minuto) e abre o robô no navegador em `http://localhost:8501`.

## Opção 2 — Publicar na Nuvem GRÁTIS (1 Link para Você e Seu Sócio)
1. Crie um repositório privado no **GitHub** chamado `avaliapro-beta` e suba os arquivos desta pasta (`app.py`, `motor_estatistico.py`, `leitor_kml_pgv.py`, `integracao_ia.py`, `exportador_excel.py`, `requirements.txt`).
2. Acesse **share.streamlit.io**, conecte sua conta GitHub e clique em **New app**.
3. Selecione o repositório `avaliapro-beta` e o arquivo principal `app.py`.
4. Clique em **Advanced settings → Secrets** e adicione sua chave do Google AI Studio:
   ```toml
   GEMINI_API_KEY = "SUA_CHAVE_AQUI"
   ```
5. Clique em **Deploy**. Em ~2 minutos o link estará no ar para você e seu sócio acessarem de qualquer computador.

## Arquivos Inclusos
- `iniciar_windows.bat` — Atalho de 1 clique para rodar no Windows.
- `app.py` — Interface web completa (4 abas + guia de padrões CAIXA).
- `motor_estatistico.py` — Regressão OLS, AICc, FIV/VIF, Shapiro-Wilk, Breusch-Pagan, White, Cook, Mahalanobis, Moran's I e texto de defesa técnica.
- `leitor_kml_pgv.py` — Leitor automático de KML IBGE (Padrão A + Padrão B) e PGV municipal.
- `integracao_ia.py` — Leitura de PDFs de laudos, fotos e anúncios via API do Gemini.
- `exportador_excel.py` — Exportação da planilha vencedora no Modo SisReN (Valor Unitário por último) ou Modo SisDEA.
- `Planilha_Mae_Completa_2027.xlsx` — Modelo oficial em branco (Apto, Casa, Lote, Comercial + Legenda).
