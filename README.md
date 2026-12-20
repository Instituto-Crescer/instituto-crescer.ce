# Instituto Crescer — Site Oficial + App Doa Anjo

Repositório oficial integrado do **Instituto Crescer** (CNPJ 09.378.267/0001-91) — *"Cultivar o saber é transformar o futuro."*

## Estrutura do Repositório (GitHub Pages)
- `index.html` — Site oficial do Instituto Crescer (logo corrigida `TRANSFORMAR`, duas sedes: Fortaleza e Caucaia, Campanha Contínua Doa Anjo o ano inteiro, Calendário de Ações e Feed Automático do Instagram `@crescerinstituto.ce`).
- `doa-anjo/index.html` — App **Doa Anjo** (Visão Doador limpa + Visão ADM · Bússola Social oculta via `?adm=1`, `#adm` ou 3 cliques no rodapé), conectado ao Google Apps Script (e-mails automáticos + Google Sheets).
- `google-apps-script-emails.gs` — Código do Google Apps Script (Doadores Ativos, Doações e Bússola Social).
- `logo-instituto-crescer-corrigida.png` — Logomarca oficial corrigida (`TRANSFORMAR`).
- `.nojekyll` — Garante publicação instantânea sem conflitos no GitHub Pages.

## Publicação Gratuita na Organização GitHub (`instituto-crescer`)
1. Suba os arquivos para a ramificação `main` do repositório `instituto-crescer.ce`.
2. Em **Settings → Pages → Build and deployment**, selecione **Deploy from a branch → `main` → `/ (root)`**.
3. Endereços ativos:
   - Site oficial: `https://instituto-crescer.github.io/instituto-crescer.ce/`
   - App Doa Anjo (Doadores): `https://instituto-crescer.github.io/instituto-crescer.ce/doa-anjo/`
   - App Doa Anjo (Acesso ADM · Bússola Social): `https://instituto-crescer.github.io/instituto-crescer.ce/doa-anjo/?adm=1`

## Ativar Fotos Automáticas do Instagram (`@crescerinstituto.ce`)
1. Crie uma conta gratuita em https://behold.so e conecte `@crescerinstituto.ce`.
2. Copie o **Feed ID** gerado e cole na linha `const BEHOLD_FEED_ID = 'SEU_FEED_ID_AQUI';` dentro do `index.html`.
3. Toda nova foto publicada no Instagram aparecerá automaticamente no site.

---
© 2026 Doa Anjo — Direitos autorais exclusivos de Patrícia Helena Bezerra da Silva.
