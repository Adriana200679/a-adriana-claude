# CLAUDE.md — Adriana Hassin · Windows 11

## Plataforma

- **OS**: Windows 11 Pro (`win32`)
- **Shell disponível**: Bash (via Git Bash) + PowerShell (via Bash tool apenas com `bash`)
- **Python**: disponível via `python` (não `python3`)
- **LibreOffice**: NÃO instalado — para exportar PPTX para PNG, usar `comtypes` + PowerPoint COM
- **Node/npm**: disponível; gerenciador de preferência a detectar por projeto

## Paths importantes

| Referência | Caminho |
|---|---|
| Diretório de trabalho principal | `C:\Users\adriana.hassin` |
| Config Claude Code | `C:\Users\adriana.hassin\.claude\` |
| Rules | `C:\Users\adriana.hassin\.claude\rules\` |
| Memory | `C:\Users\adriana.hassin\.claude\projects\C--Users-adriana-hassin\memory\` |
| Desktop (outputs de sessão) | `C:\Users\adriana.hassin\Desktop\` |

## Stack preferida (global)

Next.js · React · TypeScript · Tailwind · Supabase (PostgreSQL + RLS) · Vercel · Zod · Vitest · Playwright

## Outputs de sessão

Salvar outputs diretamente em `Desktop\<nome-do-arquivo>` — sem subdiretórios intermediários, a menos que explicitamente pedido.

## PPTX no Windows

- Geração: `python-pptx` (instalado)
- Export slides → PNG: `comtypes.client.CreateObject('PowerPoint.Application')` (PowerPoint COM)
- `RGBColor` exige 3 argumentos separados: `RGBColor(0xFF, 0xF5, 0xE6)`, nunca `RGBColor(0xFFF5E6)`
- LibreOffice indisponível — não usar `libreoffice --headless` nesta máquina

## Regras globais ativas

Ver `~/.claude/rules/` — 44 arquivos de regras carregados automaticamente.
Regras mais críticas nesta máquina:

- `prompt-protocol.md` — Rewrite + Routing obrigatório para pedidos ambíguos
- `root-cause-debugging.md` — corrigir causa raiz, nunca sintoma
- `quality-gate.md` — self-check antes de declarar completo
- `persistent-state.md` — a cada 20 tool calls, salvar estado
- `fix-verification.md` — nunca declarar fix sem verificação interativa

## MCP Servers ativos

- **Vercel** MCP (HTTP) — `https://mcp.vercel.com`
- **GitHub** MCP — issues, PRs, code search (quando disponível)

## GitHub Actions

Seguir `gha-minimal.md` — GHA é último recurso. Stack canônica (Vercel + Supabase + Railway) cobre ~85% dos casos.

## Memória persistente

Sistema de memória em `~/.claude/projects/C--Users-adriana-hassin/memory/`.
Tipos: `user`, `feedback`, `project`, `reference`.
Index em `MEMORY.md`.
