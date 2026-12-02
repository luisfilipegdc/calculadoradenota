# Calculadora de Bonificação

Importa os resultados de simulados (Estuda, Evolucional ou qualquer planilha com matrícula),
aplica a tabela de faixas e mostra a bonificação de cada estudante.

## Como usar

Abra `index.html` no navegador (ou publique a pasta no GitHub Pages).

1. **Provas** – envie a 1ª prova e, se houver, a 2ª. O sistema identifica o estudante pela
   matrícula e lê os percentuais de Ciências Humanas (CH), Ciências da Natureza (CN),
   Linguagens (LC), Matemática (MT) e Geral. No Estuda, a coluna "Desempenho" vira o Geral.
   Se alguma coluna não for reconhecida, use **Ajustar colunas**.
2. **Faixas** – cada avaliação tem as suas faixas. Ao salvar uma mudança, ela fica no
   histórico, e cada importação guarda a regra que valia naquele momento.
3. **Resultado** – percentual e bônus lado a lado. Clique no estudante para ver a conferência.
   Com duas provas, vale o maior percentual de cada área (ou, se preferir, a prova inteira
   com maior Geral). **Baixar planilha** gera um `.xlsx` com o resultado e a regra usada.

| Percentual de acertos | Bonificação (padrão) |
|---|---:|
| De 80% a 100% | +1,0 |
| De 60% a menos de 80% | +0,8 |
| De 40% a menos de 60% | +0,7 |
| De 20% a menos de 40% | +0,5 |
| Acima de 0% e abaixo de 20% | +0,3 |
| 0% | 0 ponto |
| Em branco / não fez | Sem resultado |

Os arquivos são lidos só no navegador; nenhuma nota é enviada para servidor.
As avaliações ficam guardadas no próprio navegador (localStorage).

## Testes

```bash
node --test tests/bonificacao.test.js
```
