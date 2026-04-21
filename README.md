# Lista de Chamada — PWA

## Estrutura
```
chamada-app/
├── index.html      ← Página principal
├── styles.css      ← Estilos mobile-first
├── app.js          ← Lógica do aplicativo
├── sw.js           ← Service Worker (offline)
├── manifest.json   ← Configuração PWA
└── icons/          ← Ícones para instalação
    ├── icon-192.png
    └── icon-512.png
```

## Como hospedar

### Opção 1 — Netlify (gratuito, recomendado)
1. Acesse netlify.com → "Add new site" → "Deploy manually"
2. Arraste a pasta `chamada-app` para a área de deploy
3. Pronto! Recebe URL HTTPS automática

### Opção 2 — GitHub Pages
1. Crie repositório no GitHub
2. Envie os arquivos
3. Settings → Pages → Branch main

### Opção 3 — Servidor local (testes)
```bash
cd chamada-app
python3 -m http.server 8080
# Acesse: http://localhost:8080
```

> ⚠️ O Service Worker requer HTTPS (ou localhost) para funcionar.

## Instalar no celular
- **Android (Chrome):** Menu ⋮ → "Adicionar à tela inicial"
- **iPhone (Safari):** Botão compartilhar → "Adicionar à Tela de Início"

## Uso
1. Abra o app e carregue o Excel com aba `Cad_Participante`
2. Busque/filtre e selecione os presentes
3. Toque "Adicionar à presença"
4. Na aba Presença, exporte o Excel com a coluna Nome preenchida
