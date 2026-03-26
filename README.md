# VBA-Pedagogico-Analise
Projeto desenvolvido com o intuito de fornecer um acompanhamento individualizado e pedagógico aos alunos, transformando planilhas de correção em relatórios individuais de autogestão, automatizando a geração de relatórios.

## 🚀 Funcionalidades Principais
* Processamento de Dados Brutos: Importação e tratamento de arquivos CSV de classificação de temas e assuntos.
* Análise de Dificuldade Dinâmica: Cálculo automático do nível de dificuldade das questões com base no desempenho real da turma (Muito Fácil a Muito Difícil).
* Geração em Lote (Bulk Generation): Criação automatizada de centenas de relatórios individuais em Excel e PDF.
* Consolidação de Desempenho: Atualização automática de gráficos de evolução histórica em cada arquivo de aluno.
* Segurança Avançada (VBA): Implementação do protocolo UserInterfaceOnly, garantindo que as macros operem em planilhas protegidas enquanto bloqueiam edições acidentais dos usuários.

## 🛠️ Tecnologias Utilizadas
* Excel VBA (Visual Basic for Applications): Automação de processos e manipulação de objetos de planilha.
* Integração de Arquivos: Manipulação de múltiplos Workbooks, arquivos CSV e exportação para PDF.
* Lógica Pedagógica: Filtros inteligentes para questões de idiomas e critérios de classificação por percentual de acerto.

## 📋 Estrutura do Projeto
* Etapa de Preparação: Cruzamento de gabaritos com matrizes de assuntos.
* Etapa de Análise: Diagnóstico estatístico da performance da turma.
* Etapa de Distribuição: Geração dos arquivos individuais parametrizados por turma e data de aplicação.

## ⚙️ Como Utilizar
* Nota: Este sistema foi desenhado para rodar em ambiente Windows devido às integrações de sistema de arquivos do Excel.
* Certifique-se de que o arquivo modelo.xlsx esteja na pasta raiz.
* Alimente a aba matriculas com a lista oficial de estudantes.
* Execute a macro atualizar_info_simulados e siga as instruções em tela para selecionar os arquivos de dados.
* Após a análise, os relatórios e PDFs serão gerados automaticamente nas subpastas correspondentes.

## 🖋️ Autora
Déborah Salles
* Tecnóloga em Automação de Escritórios e Secretariado pela Fatec-SP, atuando com análise de dados e automação educacional. Bacharel em História pela FFLCH-USP.
