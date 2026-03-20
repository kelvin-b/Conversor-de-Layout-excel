# Gerador de Layout para Cadastro de Peças Automotivas (VBA)

## Introdução

Em 2023, durante minha atuação na área de **tratamento e cadastro de dados de peças automotivas**, me deparei com um problema operacional que impactava diretamente a produtividade do time.

Havia a necessidade de integrar informações entre o time de catálogo e o time comercial, porém:

- Os **layouts das planilhas eram totalmente diferentes**
- O processo de conversão era **manual, repetitivo e sujeito a erros**
- Dependia de conhecimento técnico em Excel, que nem todos possuíam  
- E ainda exigia a consulta em uma base com **centenas de milhares de registros**

Além disso, eu precisava conciliar essa demanda com minhas próprias atividades, o que tornava o processo ainda mais ineficiente.

Diante desse cenário, desenvolvi um **Gerador de Layout automatizado em VBA**, capaz de:

- Buscar dados automaticamente em uma base massiva  
- Transformar e padronizar informações  
- Gerar arquivos prontos para consumo pelo time comercial  

Essa solução não só resolveu um problema individual, como também foi **adotada pelo o time**, trazendo ganhos reais de produtividade e escalabilidade.

---

## Sobre o Projeto

Este projeto consiste em uma ferramenta desenvolvida em **VBA no Excel** para automatizar a geração de layouts de dados, eliminando a necessidade de manipulação manual de planilhas.

A solução foi criada a partir de um problema real de negócio e evoluiu ao longo do tempo para lidar com **grandes volumes de dados**, mantendo a simplicidade de uso para o usuário final.

---

## Contexto

Em 2023, eu trabalhava em um setor responsável pelo **cadastro e tratamento de dados de peças automotivas**. Em determinado momento, passamos a atuar em conjunto com o time comercial, o que trouxe um novo desafio:

- Precisávamos enviar uma planilha para o comercial gerar o código interno da empresa  
- Porém, o **layout da planilha do time comercial era completamente diferente** do layout utilizado pelo time de catálogo  

Além disso:

- A pessoa responsável por fazer essa conversão **não tinha familiaridade com Excel**
- A demanda foi direcionada para mim
- Eu precisava conciliar essa nova tarefa com minhas atividades do dia a dia  

Esse processo passou a ser chamado internamente de **"gerar layout"**.

---

## Problema

O processo de conversão de layout era:

- Manual  
- Repetitivo  
- Demorado  
- Dependente de conhecimento técnico  

E havia um desafio adicional importante:

- A base de dados (relatório) possuía **mais de 500 mil registros**, chegando posteriormente a mais de **1 milhão**
- Os dados eram **constantemente atualizados**
- Apenas uma pequena parte da base era relevante em cada execução  

Ou seja, o problema envolvia não apenas transformação de dados, mas também **filtragem eficiente em grandes volumes**.

---

## Solução

Desenvolvi um **Gerador de Layout automatizado em VBA**, que transformou completamente o processo.

### Funcionamento

1. O usuário informa:
   - Marca  
   - Código do produto  

2. A ferramenta:
   - Busca automaticamente os dados complementares no relatório  
   - Filtra apenas os registros necessários  
   - Estrutura os dados no formato exigido pelo time comercial  

3. Saída:
   - Planilha pronta no layout correto  
   - Arquivo salvo automaticamente com o nome da marca  
   - Pronto para envio, sem necessidade de ajustes manuais  

---

## Evolução do Projeto

Com o crescimento da base de dados:

- O relatório ultrapassou **1 milhão de registros**
- O Excel deixou de suportar a abertura direta do arquivo  

Para contornar isso, implementei uma solução utilizando:

- **CSV** como formato de armazenamento  
- **Power Query** para:
  - Leitura eficiente dos dados  
  - Filtragem por marca e código  
  - Geração de uma base reduzida para consumo do VBA  

Essa adaptação permitiu manter:

- A performance da solução  
- A usabilidade original  
- E evitar qualquer impacto no fluxo de trabalho do time  

---

## Continuidade e Expansão

A ferramenta continua sendo utilizada pelo time até hoje.

Durante esse período:

- Surgiram novas demandas similares  
- Outras soluções paralelas foram criadas dentro do time  

Atualmente, estou conduzindo a evolução do projeto com foco em:

- Reescrita da solução em **Python**  
- Consolidação das funcionalidades em uma única ferramenta  
- Desenvolvimento de uma **interface web**  

O objetivo é transformar essa automação em uma **solução escalável e centralizada para tratamento de dados**.

---

## Tecnologias Utilizadas

- Excel  
- VBA (Visual Basic for Applications)  
- Power Query  
- CSV (para processamento de grandes volumes)  

---

## Resultados e Impacto

- Redução significativa do tempo de execução de uma tarefa manual  
- Diminuição de erros operacionais  
- Padronização do processo  
- Adoção da solução por todo o time  
- Capacidade de lidar com grandes volumes de dados (>1M registros)  

---

## Próximos Passos

- Migrar completamente para **Python**  
- Criar uma arquitetura mais escalável  
- Desenvolver uma **interface web** para facilitar o uso  
- Integrar múltiplas fontes de dados  