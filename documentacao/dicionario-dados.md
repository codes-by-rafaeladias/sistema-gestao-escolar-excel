# Dicionário de Dados

## 1. Alunos

- **ID_Aluno:** Identificador único do aluno.
- **Nome:** Nome completo do aluno.
- **Data_Nascimento:** Data de nascimento do aluno.
- **Sexo:** Sexo do aluno.
- **Cidade:** Cidade de residência do aluno.
- **Data_Matricula:** Data de matrícula do aluno no colégio.
- **ID_Turma:** Identificador da turma na qual o aluno está matriculado.
- **Status:** Indica a situação da matrícula, classificando-a como ativa ou inativa.

## 2. Turmas

- **ID_Turma:** Identificador único da turma.
- **Nome_Turma:** Nome de identificação da turma.
- **Serie:** Série escolar correspondente à turma.
- **Turno:** Período em que as aulas são realizadas, podendo ser matutino, vespertino ou noturno.
- **Professor:** Nome do professor responsável pela turma.
- **Capacidade:** Quantidade máxima de alunos que a turma pode comportar.
- **Mensalidade:** Valor da mensalidade estabelecido para a turma.
- **Ocupação:** Quantidade de alunos matriculados na turma. Fórmula: =CONT.SE(ALUNOS[ID_Turma]; [@[ID_Turma]]).

## 3. Frequência

- **ID_Registro:** Identificador único do registro de frequência.
- **ID_Aluno:** Identificador do aluno ao qual o registro de frequência pertence.
- **Data:** Data em que a frequência foi registrada.
- **Situacao:** Indica a situação de frequência do aluno, classificando-a como presente ou ausente.

## 4. Mensalidades

- **ID_Mensalidade:** Identificador único do registro de mensalidade.
- **ID_Aluno:** Identificador do aluno ao qual a mensalidade está vinculada.
- **Mes_Referencia:** Mês e ano aos quais a mensalidade se refere.
- **Data_Vencimento:** Data limite estabelecida para o pagamento da mensalidade.
- **Valor:** Valor monetário da mensalidade.
- **Status:** Indica a situação da mensalidade: paga, parcialmente paga, atrasada e pendente. Fórmula: =SES(
SOMASE(PAGAMENTOS[ID_Mensalidade];[@[ID_Mensalidade]];PAGAMENTOS[Valor_Pago])>=[@Valor];"Paga";
E(SOMASE(PAGAMENTOS[ID_Mensalidade];[@[ID_Mensalidade]];PAGAMENTOS[Valor_Pago])=0;[@[Data_Vencimento]]<HOJE());"Atrasada";
SOMASE(PAGAMENTOS[ID_Mensalidade];[@[ID_Mensalidade]];PAGAMENTOS[Valor_Pago])>0;"Parcialmente paga";
VERDADEIRO();"Pendente").

## 5. Pagamentos

- **ID_Pagamento:** Identificador único do registro de pagamento.
- **ID_Mensalidade:** Identificador da mensalidade à qual o pagamento está vinculado.
- **Data_Pagamento:** Data em que o pagamento foi realizado.
- **Valor_Pago:** Valor efetivamente pago pelo aluno.
- **Forma_Pagamento:** Método utilizado para realizar o pagamento, como dinheiro, PIX, cartão.