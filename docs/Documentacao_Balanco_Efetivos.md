# Documentação de Registro de Solução Implementada
# Balanço de Efetivos — Automação GTEL

---

**Solução:** Balanço de Efetivos — Automação de Tratamento de Dados  
**Área responsável:** Gerência de Telecomunicações (GTEL)  
**Desenvolvedor:** [Nome do desenvolvedor]  
**Data de implantação:** [dd/mm/aaaa]  
**Versão:** 1.0.0  
**Última atualização:** Junho/2026  

---

## 1. Objetivo

Automatizar o processo de tratamento, consolidação e formatação dos dados de efetivos exportados do ERP Protheus (TOTVS), gerando automaticamente uma nova aba padronizada no arquivo de análise mensal da GTEL. A solução elimina a execução manual repetitiva e sujeita a erros, reduzindo o tempo de geração do relatório de até 90 minutos para menos de 5 minutos por competência.

---

## 2. Processo Atual (Antes da Automação)

O processo de geração do Balanço de Efetivos era realizado manualmente, seguindo as etapas abaixo:

1. Acessar o sistema Protheus e exportar o relatório de efetivos no formato Excel.
2. Abrir simultaneamente o arquivo exportado e o arquivo de análise (Resumo).
3. Remover manualmente colunas desnecessárias do arquivo exportado.
4. Filtrar e excluir funcionários com situação de folha "A" (afastados).
5. Remover registros do Centro de Custo "100 SEDE", com exceção de colaborador específico.
6. Copiar e colar os dados no arquivo Resumo, criando uma nova aba com a data de referência.
7. Organizar os dados por cliente/Centro de Custo em ordem alfabética.
8. Criar e formatar manualmente a tabela de resumo (equivalente à tabela dinâmica) com cabeçalhos, totais e formatação condicional.
9. Inserir manualmente as fórmulas de cálculo de Total e Encargos.
10. Ajustar formatações de moeda, data e número.

**Tempo estimado:** 45 a 90 minutos por competência, dependendo do volume de dados.  
**Riscos identificados:** Erros de copiar/colar, esquecimento de filtros, inconsistência na formatação entre competências.

---

## 3. Novo Processo (Com a Automação)

Com a solução implementada, o processo resume-se a:

1. Acessar o sistema Protheus e exportar o relatório de efetivos no formato Excel.
2. Abrir o programa **"Balanço de Efetivos"** (arquivo `Balanco de Efetivos.exe`).
3. No campo **"Planilha de origem"**, selecionar o arquivo exportado do Protheus.
4. No campo **"Planilha de análise"**, selecionar o arquivo Resumo mensal.
5. Verificar ou ajustar o **nome da nova aba** (preenchido automaticamente com a data atual).
6. Clicar em **"Processar"** e aguardar a conclusão.
7. Abrir o arquivo Resumo no Excel e validar a nova aba gerada.

**Tempo estimado:** 2 a 5 minutos por competência.  
**Resultado:** Aba criada com formatação padronizada, fórmulas inseridas, tabela de resumo calculada e backup automático realizado.

---

## 4. Benefícios para a Corporação

| Benefício | Descrição |
|-----------|-----------|
| **Redução de tempo** | De até 90 minutos para menos de 5 minutos por competência |
| **Padronização** | Formatação, fórmulas e estrutura sempre idênticos entre competências |
| **Redução de erros** | Eliminação de erros de digitação, filtros esquecidos e cópias incorretas |
| **Rastreabilidade** | Backup automático gerado antes de cada processamento |
| **Escalabilidade** | Facilidade de adaptação para novos centros de custo ou requisitos futuros |
| **Independência operacional** | Qualquer colaborador da área pode executar o processo sem treinamento técnico |

---

## 5. Impactos

### 5.1 Impactos Positivos
- Redução expressiva do tempo dedicado a atividades operacionais e repetitivas.
- Maior confiabilidade e consistência dos dados apresentados à gestão.
- Liberação de tempo para atividades analíticas e de maior valor agregado.
- Processo auditável: o log de execução registra cada etapa realizada.

### 5.2 Impactos Negativos / Riscos Residuais
- A solução depende da estrutura de colunas padrão do relatório Protheus. Alterações no layout do relatório pelo fornecedor podem exigir atualização do programa.
- O arquivo de análise (Resumo) não pode ter uma aba com o mesmo nome da que será criada.
- Em caso de erro durante o processamento, o backup gerado automaticamente permite restauração do arquivo original.

---

## 6. Premissas

- O relatório exportado do Protheus deve conter obrigatoriamente as seguintes colunas: **Matricula, Nome, Centro Custo, Descr.CCusto, Data Admis., Sit. Folha, Desc.Funcao, Salario, Desc. Depto, Estado, Municipio**.
- A linha 0 (zero) do arquivo exportado contém o título do relatório ("Listagem do Browse") e a linha 1 contém os cabeçalhos das colunas — esta é a estrutura padrão de exportação do Protheus.
- O arquivo de análise (Resumo) deve ser um arquivo `.xlsx` válido e acessível.
- O nome da aba informado não pode coincidir com o nome de nenhuma aba já existente no arquivo Resumo.
- O programa deve ser executado em um computador com Windows 10 ou superior.

---

## 7. Passo a Passo Detalhado

### 7.1 Exportação do Protheus
1. Acesse o módulo de RH/Folha do Protheus.
2. Acesse o relatório de listagem de efetivos.
3. Exporte o relatório no formato Excel (`.xlsx` ou `.xls`).
4. Salve o arquivo exportado em local de fácil acesso (ex.: Área de Trabalho).

### 7.2 Execução do Programa
1. Localize e abra o arquivo `Balanco de Efetivos.exe`.
2. A janela do programa será exibida com o ícone GTEL na barra de tarefas.
3. **Planilha de origem:** clique em "Selecionar…" e localize o arquivo exportado do Protheus.
4. **Planilha de análise:** clique em "Selecionar…" e localize o arquivo Resumo (ex.: `Resumo - Balanço Efetivos - Heber.xlsx`).
5. **Nome da nova aba:** verifique se a data está correta no formato "DD MM AAAA". Altere se necessário.
6. Clique em **"Processar"**.
7. Acompanhe o progresso na área de log de execução na parte inferior da janela.
8. Ao finalizar, uma mensagem de confirmação exibirá o resumo: número de funcionários inseridos e número de grupos.

### 7.3 Validação
1. Abra o arquivo Resumo no Excel.
2. Verifique se a nova aba foi criada com o nome correto.
3. Confira a tabela de resumo no topo da aba (equivalente à tabela dinâmica).
4. Confira as tabelas empilhadas por cliente abaixo do resumo.

---

## 8. Requisitos de Sistema

| Requisito | Especificação |
|-----------|---------------|
| **Sistema Operacional** | Windows 10 ou superior |
| **Uso via executável (.exe)** | Nenhuma instalação adicional necessária |
| **Uso via script Python** | Python 3.10 ou superior |
| **Bibliotecas Python** | `openpyxl >= 3.1.0`, `pandas >= 2.0.0` |
| **Espaço em disco** | ~50 MB (executável + dependências empacotadas) |

---

## 9. Sugestões para Aprimoramentos Futuros

- **Configuração persistente:** Salvar automaticamente os últimos caminhos de arquivo utilizados, evitando nova seleção a cada uso.
- **Validação prévia:** Verificar a estrutura do arquivo de origem antes de iniciar o processamento, com mensagem de erro clara caso colunas estejam ausentes.
- **Processamento em lote:** Permitir processar múltiplas competências de uma vez, selecionando vários arquivos de origem.
- **Relatório de execução:** Gerar um arquivo `.txt` ou `.log` com o histórico das execuções realizadas.
- **Atualização automática:** Mecanismo de verificação de nova versão disponível ao abrir o programa.

---

*Documento gerado em Junho/2026 — GTEL*
