# 🎂 Lembrete de Aniversários — Grupo Drumattos

Envia automaticamente lembretes de aniversário e aniversário de casa pelo WhatsApp todos os dias às **8h da manhã**, usando a **Meta WhatsApp Business Cloud API**.

Roda no **GitHub Actions** (gratuito) — não depende do PC estar ligado.

---

## Como funciona

```
Planilha Excel (OneDrive)
        │
        │  2_atualizar_excel.bat  (você roda quando atualizar a planilha)
        ▼
Repositório GitHub  ◄──────────────────────────────────────────────────────┐
        │                                                                   │
        │  GitHub Actions roda todo dia às 8h                              │
        ▼                                                                   │
Script Python lê a planilha                                                │
        │                                                                   │
        ├─ Quem faz aniversário hoje?                                      │
        ├─ Quem completa anos de casa hoje?                                │
        ├─ Quem deve receber o lembrete? (aba Destinatarios)              │
        │                                                                   │
        ▼                                                                   │
Meta WhatsApp API envia mensagem para cada destinatário                    │
        │                                                                   │
        └─ Grava log do envio em log/enviados_AAAA.csv ───────────────────┘
```

---

## Estrutura de arquivos

```
AniversariosAPI/
├── enviar_aniversarios_api.py     ← script principal
├── Aniversariantes.xlsm           ← cópia da planilha (atualizada pelo .bat)
├── requirements.txt               ← dependências Python (openpyxl)
├── .gitignore                     ← exclui log/, temporários, .env
│
├── 1_configurar_git.bat           ← roda UMA VEZ na instalação
├── 2_atualizar_excel.bat          ← roda sempre que atualizar a planilha
│
└── .github/
    └── workflows/
        └── enviar_aniversarios.yml  ← agendamento no GitHub Actions (8h todo dia)
```

---

## Planilha Excel

O arquivo `Aniversariantes.xlsm` precisa ter duas abas:

### Aba `Colaboradores`
| Coluna | Conteúdo |
|--------|----------|
| A (0) | NOME |
| C (2) | FUNCAO (cargo) |
| E (4) | DTNASCIMENTO |
| F (5) | DATAADMISSAO |
| I (8) | NOME_FILIAL |
| K (10) | Liderança (S/N) |
| L (11) | Ativo (S/N) |
| M (12) | Cód. (código da unidade) |

### Aba `Destinatarios`
| Coluna | Conteúdo | Exemplo |
|--------|----------|---------|
| A | Nome | Fátima |
| B | Telefone | 5581991100366 |
| C | Tipo | `todos` ou `lideranca` |
| D | Unidades (opcional) | `CAM - Shopping ID;CAM - Riomar` |

- **`todos`** → recebe aniversários de todos os colaboradores
- **`lideranca`** → recebe só aniversários de lideranças
- **Coluna D vazia** → recebe de todas as unidades
- **Coluna D preenchida** → recebe só das unidades listadas (separadas por `;`)

---

## Configuração inicial (feita uma vez)

### 1. Credenciais da Meta WhatsApp API

As credenciais ficam nos **GitHub Secrets** (nunca no código):

| Secret | Valor |
|--------|-------|
| `WHATSAPP_TOKEN` | Token permanente do Sistema User (Meta Business Manager) |
| `PHONE_NUMBER_ID` | ID do número de produção |

Para configurar: GitHub → repositório → **Settings** → **Secrets and variables** → **Actions** → **New repository secret**

### 2. Template de mensagem

O template `lembrete_aniversario` precisa estar **aprovado** no Meta WhatsApp Manager.

Mensagem que os destinatários recebem:
```
Olá, {Nome}! Seguem os lembretes de aniversário do dia:

🎂 *Aniversariantes:*
- NOME DO COLABORADOR, CARGO de UNIDADE

🏢 *Aniversário de Casa:*
- NOME DO COLABORADOR, CARGO de UNIDADE (X anos de casa)

_Endomarketing Drumattos_
```

---

## Uso no dia a dia

### Atualizar a planilha

Sempre que o RH atualizar a planilha no OneDrive, rode:

```
2_atualizar_excel.bat
```

Isso copia a planilha para o repositório e envia para o GitHub. O próximo disparo das 8h já vai usar a versão atualizada.

### Testar sem enviar (simulação)

```powershell
py enviar_aniversarios_api.py --simular
```

Mostra exatamente o que cada destinatário receberia hoje, sem enviar nada.

### Testar uma data específica

```powershell
py enviar_aniversarios_api.py --simular --data 25/12
```

### Testar envio real (tudo vai para um número só)

```powershell
py enviar_aniversarios_api.py --numero-teste 5581993027984
```

Envia todas as mensagens para o número informado. Use para confirmar que a API está entregando antes de deixar rodar automaticamente.

### Rodar de verdade localmente

```powershell
py enviar_aniversarios_api.py
```

Requer as variáveis de ambiente `WHATSAPP_TOKEN` e `PHONE_NUMBER_ID` definidas.

---

## GitHub Actions — agendamento automático

O arquivo `.github/workflows/enviar_aniversarios.yml` agenda o script para rodar todo dia às **8h BRT (11h UTC)**.

Para rodar manualmente pelo GitHub: **Actions** → **Lembrete Aniversarios WhatsApp** → **Run workflow**

---

## Logs

Cada envio é registrado em `log/enviados_AAAA.csv` (a pasta `log/` fica local — não vai para o GitHub).

| Coluna | Conteúdo |
|--------|----------|
| data | Data do envio |
| telefone | Número do destinatário |
| destinatario | Nome do destinatário |
| detalhe | ID da mensagem (sucesso) ou erro |
| status | `SUCESSO` ou `FALHA` |

O script evita enviar duplicado: se já enviou para um número hoje, pula automaticamente.

---

## Dependências

- Python 3.9+
- `openpyxl` (leitura do Excel)
- Conta Meta Business com WhatsApp Business API ativa
- Template `lembrete_aniversario` aprovado pela Meta

Instalar dependências:
```powershell
pip install -r requirements.txt
```

---

## Diferença em relação ao script anterior

| | Script antigo | Este script |
|--|--------------|-------------|
| Como envia | Abre Edge + WhatsApp Web | Meta WhatsApp API (HTTP) |
| Precisa do PC ligado? | Sim | Não (roda no GitHub) |
| Precisa de QR Code? | Sim (sessão pode expirar) | Não |
| Velocidade | ~15s por mensagem | ~2s por mensagem |
| Confiabilidade | Depende da interface web | API oficial Meta |

O script antigo (`enviar_aniversarios.py`) continua funcionando na pasta original e **não foi modificado**.
