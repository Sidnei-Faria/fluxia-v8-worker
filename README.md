# Deploy do Worker V8

Este serviço é o robô que o painel PHP chama para abrir o V8 com Playwright, coletar propostas e gerar XLSX/CSV.

Ele não deve ficar dentro da `public_html`.

## Variáveis obrigatórias

Configure no ambiente do serviço:

```env
API_KEY=uma-chave-longa-e-secreta
PLAYWRIGHT_HEADLESS=true
STORAGE_DIR=/app/storage
```

O serviço também usa `PORT` quando a plataforma fornece essa variável. Se não fornecer, usa `3018`.

## Docker

O `Dockerfile` já instala Node, dependências e Chromium do Playwright:

```bash
docker build -t fluxia-v8-worker .
docker run -p 3018:3018 -e API_KEY=uma-chave-longa-e-secreta fluxia-v8-worker
```

Teste:

```bash
curl http://localhost:3018/health
```

Resposta esperada:

```json
{"ok":true,"service":"fluxia-v8-worker"}
```

## Depois de publicar

Copie a URL pública do worker e configure no `config_FT.php` do painel:

```php
define('PEF_V8_WORKER_API_BASE', 'https://url-publica-do-worker');
define('PEF_V8_WORKER_API_KEY', 'a-mesma-API_KEY-do-worker');
define('PEF_V8_CRYPTO_KEY', 'outra-chave-longa-para-criptografar-senha');
```
