# 📑 Organizador de Declaração de Imposto de Renda (Excel)

Planilha em Excel para reunir, de forma organizada e validada, as informações necessárias para a declaração do Imposto de Renda Pessoa Física: dados do titular, informes de rendimentos bancários e entradas de receita mês a mês.

Projeto desenvolvido no desafio **"Criando um Organizador de Declaração de Imposto de Renda"** da [DIO](https://www.dio.me/).

---

## 🎯 Objetivo

Na época da declaração, as informações costumam estar espalhadas: documentos pessoais, informes de vários bancos, holerites e recibos de trabalhos avulsos. A ideia deste projeto é ter **um único arquivo** onde tudo fica reunido, com:

- **navegação por menu**, como em um aplicativo;
- **validações automáticas**, que impedem dados em formato errado;
- **totais calculados por fórmula**, sem conta manual.

---

## 🗂️ Estrutura da planilha

| Aba | O que guarda |
|---|---|
| **TITULAR** | Dados pessoais: nome, CPF, nascimento, título de eleitor, cônjuge, endereço, contatos e situação da declaração (alterações, dependente, residência no exterior) |
| **INFORMES** | Até 6 bancos/instituições vinculados ao CPF, com saldo em 31/12 e o nome do arquivo do informe de rendimentos |
| **NOTAS** | Lançamentos de receita (data, categoria, descrição e valor), com total geral e resumo por categoria |
| **TABELAS** *(oculta)* | Listas de apoio usadas nas validações: 50 bancos (código e nome), categorias de receita e SIM/NÃO |

---

## ⚙️ Funcionalidades

### Navegação
- Barra superior com menu **TITULAR · INFORMES · NOTAS** em todas as telas, com a aba atual destacada.
- Botões **◀ ANTERIOR** e **PRÓXIMO ▶** para seguir o fluxo de preenchimento.
- Painéis congelados: o menu fica sempre visível ao rolar a tela.

### Validação de dados
| Campo | Regra |
|---|---|
| CPF | Somente números, até 11 dígitos |
| Nascimento | Data válida, entre 1900 e hoje |
| CEP | Somente números, 8 dígitos |
| E-mail | Precisa conter `@` e `.` |
| Nome | Máximo de 80 caracteres |
| Perguntas SIM/NÃO | Lista suspensa |
| Banco | Lista suspensa com 50 instituições (aba TABELAS) |
| Saldos e valores | Número maior ou igual a zero |
| Categoria da receita | Lista: Holerite, CNPJ, Freelance, Aluguel, Outros |

Cada validação tem **mensagem de ajuda** ao selecionar a célula e **mensagem de erro** explicando o que corrigir.

### Formatações personalizadas
Os números são digitados "limpos" e a planilha formata sozinha:

| Digitado | Exibido |
|---|---|
| `12345678909` | `123.456.789-09` |
| `14000000` | `14000-000` |
| `16990000000` | `(16) 99000-0000` |
| `123456789012` | `1234 5678 9012` |
| `5230,45` | `R$ 5.230,45` |

### Fórmulas
- **Rua abreviada**: corta o endereço em 30 caracteres para os campos com limite de tamanho
  `=SE(D14="";"";SE(NÚM.CARACT(D14)>30;ESQUERDA(D14;30)&"...";D14))`
- **Link de e-mail**: cria um atalho `mailto:` a partir do e-mail digitado
  `=HIPERLINK("mailto:"&D19;"✉ enviar e-mail")`
- **Total dos informes**: `=SOMA(F9:F14)`, e a contagem de bancos informados: `=CONT.VALORES(D9:D14)`
- **Resumo por categoria** na aba NOTAS: `=SOMASE($D$9:$D$33;I9;$F$9:$F$33)`

### Identidade visual
- Paleta em tons de roxo, fonte Arial, linhas de grade ocultas.
- **Células amarelas = campos para preencher**; as cinzas são automáticas.

---

## 🖼️ Telas

### 1. Titular
![Tela Titular](images/01-titular.png)

### 2. Informes de rendimentos
![Tela Informes](images/02-informes.png)

### 3. Notas e holerites
![Tela Notas](images/03-notas.png)

> Os dados mostrados são **fictícios**, apenas para exemplo de preenchimento.

---

## ▶️ Como usar

1. Baixe o arquivo [`organizador-ir.xlsx`](organizador-ir.xlsx).
2. Abra no Excel (recomendado Microsoft 365 / Excel 2016 ou superior).
3. Apague os dados de exemplo das células amarelas e preencha com os seus.
4. Use o menu superior ou os botões Anterior/Próximo para navegar entre as telas.
5. Na aba **INFORMES**, anote no campo *Anexo* o nome do PDF de cada informe (ou insira um link para o arquivo).

> 🔒 **Privacidade:** a planilha guarda dados pessoais. Mantenha sua cópia preenchida apenas no seu computador e **nunca** a publique no GitHub.

---

## 🧠 O que aprendi

- Planejar uma planilha como se fosse um **aplicativo**: telas, menu e fluxo de preenchimento.
- Usar **validação de dados** (listas, datas, números, tamanho de texto e fórmulas personalizadas) para evitar erros de digitação.
- Criar **formatos de número personalizados** para CPF, CEP, telefone e moeda.
- Montar a **navegação com hiperlinks internos** entre as abas.
- Usar uma **aba oculta de apoio** para centralizar listas e facilitar a manutenção.
- Somar por categoria com **SOMASE** e combinar funções de texto (**SE**, **NÚM.CARACT**, **ESQUERDA**).
- Documentar um projeto com **README em Markdown** e publicá-lo no **GitHub**.

---

## 🛠️ Tecnologias

- Microsoft Excel
- Markdown
- Git e GitHub

---

## 👩‍💻 Autora

**Daniela** · [github.com/daniandrea-oliv](https://github.com/daniandrea-oliv)

Desafio proposto pela [DIO](https://www.dio.me/), com base nas aulas do especialista Felipe Aguiar.
