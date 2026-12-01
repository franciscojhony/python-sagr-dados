# Categorização das despesas e tipos de ingrediente da nutrição (01/12/2026)

## Aba 3 – Categorizar no SISGI
- **TE ROSCAVEL não mudou:** estava fora do mês filtrado (setembro × dezembro). O filtro de mês é usado de propósito, para não ler dados demais.
- **Relatório:**
  - a aba RESUMO mostra os filtros usados (descrição, mês, escola, limite e modo);
  - foi criada a coluna **SITUAÇÃO NO SISGI** (Sugerida / Conferida / Sem categoria).
- **Abas 2 e 3:** os cards ficam um abaixo do outro e os campos lado a lado (`card-grid stack`, `filtros4`, `filtros2`).

## Modelo × planilha
- O teste foi um TF-IDF + LinearSVC com os dados da homologação. O histórico tem erros, e o modelo reproduz esses erros: por enquanto ele só serve para auditar a planilha.
- **Plano:**
  1. importar lotes na produção;
  2. o departamento categoriza à mão no SisGI;
  3. rodar a aba 3 em "Corrigir todos" + **Apenas simular**;
  4. rodar `comparar_lote.py`, que mede o acerto da planilha e acumula `relatorios_categorizacao/base_treino.csv`.
- A folha da reunião com o departamento é `criterios_categorizacao.xlsx`.
- A produção do SisGI ainda está vazia. Os dados da homologação **não** serão reaproveitados.

## Alimentação = tipos de ingrediente da nutrição
- **Decisão:** as subcategorias de ALIMENTAÇÃO (MERENDA ESCOLAR) passam a ser a coluna C (Tipo Ingrediente) da planilha `arquivos-nutricao/44 - Ingredientes…xls`:
  - IN NATURA OU MINIMAMENTE PROCESSADO;
  - INGREDIENTE CULINÁRIO;
  - PROCESSADOS E ULTRAPROCESSADOS.
- A coluna B (Ingrediente) é a base de treino.
- **Script `sisgi/script_atualiza/44_despesas_subcategoria_tipo_ingrediente.sql`** (só registros, pode rodar mais de uma vez):
  - foi executado na homologação;
  - renomeou os ids 1, 42 e 24;
  - Carnes, Estocáveis e Laticínios continuam lá porque ainda têm itens.
- **`categorias_despesas.xlsx`:** as regras de alimentação foram convertidas para os 3 tipos.
  - 616 ingredientes da planilha 44 entraram como palavras-chave;
  - 57 regras foram classificadas por mim e estão marcadas "CONFERIR com a nutrição";
  - ficaram 1.529 regras ativas, todas válidas no SisGI;
  - a planilha reconhece 97,4% dos itens de alimentação da homologação.
- **Modelo de tipo:** acerta 99% dos ingredientes da lista, mas só 68% de um produto novo. O caminho é ampliar a lista com a nutrição.
- **`arquivos-nutricao/produtos_sem_tipo_para_nutricao.xlsx`:** 167 produtos (643 itens) para a nutrição informar o tipo, mais 3 nomes que a planilha 44 traz com dois tipos.

## Pendências
- **Nutrição:** a equipe preenche a lista. Depois, incorporar as respostas na planilha e retreinar.
- **Homologação:** recategorizar Carnes, Estocáveis e Laticínios ("Corrigir todos", simular antes) e rodar o script 44 de novo.
- **Entrega do SisGI:** levar o script 44 para `z:\script_atualiza`. As páginas de ajuda `despesas_gerencial_categorias.php` e `despesas_publicas_categorias.php` ainda citam as subcategorias antigas.
- **Planilha:** corrigir as regras que pegam itens que não são alimento (ÓLEO em "micro óleo", CHÁ em aromatizante, CARNE em "faca para carne").
