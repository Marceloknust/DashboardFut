# 🚀 Guia de Deploy — Dashboard Futebol 6x6

Este guia explica como publicar o dashboard na internet usando **Streamlit Community Cloud** (gratuito).

---

## 📋 Pré-requisitos

1. Conta no [GitHub](https://github.com) (gratuito)
2. Conta no [Streamlit Community Cloud](https://share.streamlit.io) (gratuito, login com GitHub)

---

## Passo 1: Criar repositório no GitHub

1. Acesse [github.com/new](https://github.com/new)
2. Nome do repositório: `dashboard-fut` (ou outro de sua preferência)
3. Marque como **Public** (necessário para o plano gratuito do Streamlit Cloud)
4. Clique em **Create repository**

## Passo 2: Enviar os arquivos para o GitHub

Abra o terminal na pasta `DashboardFut` e execute:

```bash
cd D:\Porno\DashboardFut
git init
git add app.py requirements.txt dados_fut_copia.xlsx .streamlit/config.toml
git commit -m "Dashboard Futebol 6x6 - versão Streamlit"
git branch -M main
git remote add origin https://github.com/SEU_USUARIO/dashboard-fut.git
git push -u origin main
```

> **Substitua** `SEU_USUARIO` pelo seu nome de usuário do GitHub.

## Passo 3: Deploy no Streamlit Community Cloud

1. Acesse [share.streamlit.io](https://share.streamlit.io) e faça login com GitHub
2. Clique em **"New app"**
3. Preencha:
   - **Repository**: `SEU_USUARIO/dashboard-fut`
   - **Branch**: `main`
   - **Main file path**: `app.py`
4. Clique em **"Deploy!"**

Pronto! Em poucos minutos seu dashboard estará online com uma URL pública tipo:  
`https://seu-usuario-dashboard-fut.streamlit.app`

---

## 🔄 Como Atualizar os Dados Semanalmente

### Opção A: Atualização Manual (mais simples)

1. Atualize o arquivo `dados_fut_copia.xlsx` com os novos dados
2. Envie para o GitHub:

```bash
cd D:\Porno\DashboardFut
git add dados_fut_copia.xlsx
git commit -m "Atualização semanal dos dados"
git push
```

O Streamlit Cloud detecta a mudança e **reinicia o app automaticamente** com os dados atualizados.

### Opção B: Script de atualização automática

Crie um arquivo `atualizar.bat` na pasta `DashboardFut`:

```bat
@echo off
cd /d D:\Porno\DashboardFut
copy /Y "c:\Users\PC_KNUST\OneDrive\Documentos\dados fut.xlsx" dados_fut_copia.xlsx
git add dados_fut_copia.xlsx
git commit -m "Atualização automática %date%"
git push
echo Dados atualizados e publicados!
pause
```

Execute este `.bat` toda semana após atualizar a planilha original.

### Opção C: Agendamento automático com Windows (Agendador de Tarefas)

1. Abra o **Agendador de Tarefas** do Windows (pesquise "Agendador" no menu Iniciar)
2. Clique em **"Criar Tarefa Básica"**
3. Nome: `Atualizar Dashboard Fut`
4. Gatilho: **Semanalmente** → escolha o dia e horário desejado
5. Ação: **Iniciar um programa**
6. Programa: `D:\Porno\DashboardFut\atualizar.bat`
7. Conclua o assistente

O dashboard será atualizado automaticamente toda semana!

---

## 🌐 Domínio Personalizado (Opcional)

Se quiser um domínio personalizado (ex: `futdashboard.com.br`):

1. Registre um domínio (Registro.br para `.com.br` ou Namecheap/Cloudflare para outros)
2. No painel DNS do seu domínio, crie um registro CNAME:
   - **Nome**: `@` ou `www`  
   - **Valor**: `seu-usuario-dashboard-fut.streamlit.app`
3. No Streamlit Cloud, vá em **Settings** do app → **Custom domain** e adicione seu domínio

---

## 📁 Estrutura Final do Projeto

```
DashboardFut/
├── .streamlit/
│   └── config.toml        # Tema escuro personalizado
├── app.py                  # Aplicação Streamlit (dashboard)
├── dados_fut_copia.xlsx    # Dados das partidas
├── requirements.txt        # Dependências Python
├── atualizar.bat            # (opcional) Script de atualização
├── gerar_dashboard.py      # (legado) Gerador HTML antigo
└── dashboard_fut.html      # (legado) Dashboard HTML antigo
```

---

## ❓ FAQ

**P: O Streamlit Community Cloud é realmente gratuito?**  
R: Sim! Permite múltiplos apps públicos sem custo.

**P: O app fica fora do ar se eu não acessar?**  
R: Após alguns dias sem acesso, o app "hiberna" mas volta ao ar automaticamente quando alguém acessa (pode demorar ~30 segundos na primeira visita).

**P: Como ver os logs se algo der errado?**  
R: No Streamlit Cloud, clique em **"Manage app"** → **"Logs"** para ver erros.

**P: Posso tornar o repositório privado?**  
R: Sim, mas apenas com conta GitHub paga ou plano Streamlit Teams.
