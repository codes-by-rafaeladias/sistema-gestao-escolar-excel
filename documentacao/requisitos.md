# Sistema de Gestão de Ensino

- Tecnologia principal: Microsoft Excel
- Recursos: Fórmulas, tabelas, gráficos, Tabelas Dinâmicas, Power Query, Macros e VBA.
- Objetivo: Desenvolver um sistema de ensino capaz de armazenar e gerenciar informações acadêmicas e financeiras.
- Proposta: Simular a administração de um colégio de pequeno porte.

## 1. Contextualização

Um colégio de um pequeno porte (contendo 150 alunos, 6 turmas e 15 funcionários) necessita um sistema simples mas organizado e automático que permita acompanhar o desempenho de seus alunos e controlar as atividades financeiras da instituição.
A solução será desenvolver um sistema no Excel para centralizar essas informações e automatizar parte das atividades.

## 2. Requisitos Funcionais

1 - Cadastro e consulta de alunos
2 - Cadastro e a consulta de turmas
3 - Relacionar alunos às respectivas turmas
4 - Registrar mensalidades dos alunos
5 - Registrar pagamentos realizados
6 - Identificar mensalidades pagas, pendentes e atrasadas
7 - Registrar a frequência dos alunos
8 - Permitir consultas por aluno, turma e período
9 - Apresentar indicadores acadêmicos e financeiros
10 - Disponibilizar um dashboard gerencial
11 - Permitir atualização dos dados importados
12 - Oferecer uma interface organizada para navegação

## 3. Regras de Negócio

1 - Todo aluno deve possuir um código de identificação único
2 - Cada aluno deve estar associado a uma turma
3 - Uma turma possui limite máximo de alunos
4 - Cada mensalidade deve estar vinculada a um aluno
5 - Uma mensalidade é considerada paga quando seu valor integral foi recebido
6 - Uma mensalidade é considerada pendente quando ainda não foi paga e está dentro do prazo
7 - Uma mensalidade é considerada atrasada quando a data de vencimento passou e não houve pagamento integral
8 - Pagamentos parciais devem ser considerados no cálculo do saldo devedor
9 - A frequência deve ser registrada por aluno e data
10 - A frequência média deve considerar os registros de presença e ausência
11 - O faturamento previsto considera o valor das mensalidades lançadas
12 - A receita recebida considera os pagamentos efetivamente registrados
13 - Os indicadores devem refletir os dados atualizados
14 - Os registros devem manter seus identificadores para permitir o relacionamento entre as tabelas

## 4. Indicadores

- Total de alunos;
- Alunos por turma;
- Ocupação das turmas;
- Frequência média;
- Faturamento previsto;
- Receita recebida;
- Inadimplência;
- Evolução da receita.