# Changelog — Balanço de Efetivos GTEL

Todas as mudanças relevantes desta solução são documentadas aqui.
Formato baseado em [Keep a Changelog](https://keepachangelog.com/pt-BR/1.0.0/).

---

## [1.0.0] — 2026-06-17

### Adicionado
- Interface gráfica completa com seleção de planilha de origem (Protheus), planilha de análise (Resumo) e nome da nova aba.
- Ícone oficial GTEL (`iconegtel.ico`) aplicado na janela, barra de tarefas e executável.
- Área de log de execução em tempo real dentro da própria janela.
- Processamento em segundo plano (threading) para não travar a interface durante execuções longas.
- **Parte 1:** Leitura e tratamento da planilha exportada do Protheus — filtragem de colunas, remoção de afastados (Sit. Folha = "A") e remoção do CC "100 SEDE" com exceção configurada.
- **Parte 2:** Geração de tabelas empilhadas por cliente/Descr.CCusto em ordem alfabética, com fórmulas de Total e Encargos.
- **Parte 3:** Geração de tabela-resumo equivalente à tabela dinâmica, com formatação condicional (escala de cores verde–amarelo–vermelho) na coluna "Média de com encargos".
- Backup automático do arquivo Resumo antes de cada processamento.
- Compatibilidade com distribuição via executável `.exe` (PyInstaller).
- Script `compilar.bat` para geração do executável.

---

## Próximas versões (backlog)

- Configuração persistente dos caminhos de arquivo (salvar última seleção).
- Suporte a múltiplas competências em lote.
- Validação prévia de colunas antes de iniciar o processamento.
