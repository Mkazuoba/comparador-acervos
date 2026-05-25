# Comparador de Acervos

Aplicação web para comparar acervos de livros e buscar por similaridade em planilhas.

## Funcionalidades

- **Comparar Acervos** — compara duas planilhas e encontra títulos em comum, mesmo com diferenças de escrita, autor invertido ou nome do autor no título
- **Busca por Similaridade** — busca em qualquer coluna de uma planilha por termos aproximados

---

## Como rodar localmente

### 1. Instalar dependências
```bash
pip install -r requirements.txt
```

### 2. Rodar o servidor
```bash
python app.py
```

Acesse: http://localhost:5000

---

## Deploy no Railway (gratuito)

1. Crie uma conta em [railway.app](https://railway.app)
2. Clique em **New Project → Deploy from GitHub**
3. Suba este projeto no GitHub (ou use **Deploy from local** com a CLI)
4. O Railway detecta o `Procfile` automaticamente e faz o deploy

### Usando a CLI do Railway
```bash
npm install -g @railway/cli
railway login
railway init
railway up
```

---

## Deploy no Render (gratuito)

1. Crie uma conta em [render.com](https://render.com)
2. Clique em **New → Web Service**
3. Conecte seu repositório GitHub
4. Configure:
   - **Build Command:** `pip install -r requirements.txt`
   - **Start Command:** `gunicorn app:app`
5. Clique em **Create Web Service**

---

## Estrutura do projeto

```
comparador-acervos/
├── app.py              # servidor Flask + lógica de comparação
├── requirements.txt    # dependências Python
├── Procfile            # instrução de start para Railway/Render
├── static/
│   └── style.css       # estilos
└── templates/
    ├── base.html       # layout base com navegação
    ├── index.html      # página inicial
    ├── comparador.html # ferramenta de comparação
    └── busca.html      # busca por similaridade
```
