# 💼 Organizador Financeiro — Google Sheets

Ferramenta completa de organização financeira com suporte a BRL, EUR e GBP, dashboard com câmbio ao vivo, categorização de gastos, acompanhamento do apartamento e importação de extratos CSV.

---

## 🚀 Como Instalar (Passo a Passo)

### Opção A — Copiar manualmente (recomendado para iniciantes)

1. Abra o [Google Sheets](https://sheets.google.com) e crie uma **nova planilha**
2. Clique em **Extensões → Apps Script**
3. Delete o conteúdo padrão
4. Para cada arquivo `.js` e `.html` deste repositório, crie um arquivo correspondente no Apps Script:
   - Clique em **+ → Script** para arquivos `.js`
   - Clique em **+ → HTML** para arquivos `.html`
   - Cole o conteúdo de cada arquivo
5. Salve o projeto (Ctrl+S)
6. Volte para a planilha e **recarregue a página**
7. Clique no menu **💼 Finanças → 🚀 Configurar Planilha (1ª vez)**
8. Autorize as permissões quando solicitado

### Opção B — Via clasp (para desenvolvedores)

```bash
# Instalar clasp
npm install -g @google/clasp

# Login
clasp login

# Criar novo projeto Apps Script ligado a uma planilha
clasp create --type sheets --title "Financeiro"

# Atualizar .clasp.json com o scriptId gerado
# Fazer push dos arquivos
clasp push

# Abrir no navegador
clasp open
```

---

## 📋 Estrutura das Abas

| Aba | Função |
|-----|--------|
| 📊 Dashboard | Visão geral com totais, câmbio ao vivo e resumo por categoria |
| 💳 Transações | Todas as transações — editável diretamente |
| 🇧🇷 Gastos BRL | Visão filtrada apenas para transações em Real |
| 🇪🇺 Gastos EUR | Visão filtrada apenas para transações em Euro |
| 🇬🇧 Gastos GBP | Visão filtrada apenas para transações em Libra |
| 🏠 Apartamento | Acompanhamento da entrada + boletos mensais |
| 📁 Categorias | Lista de categorias/subcategorias (editável) |
| ⚙️ Configurações | Câmbio ao vivo via Google Finance |
| 📥 Importar | Instruções e área de importação |

---

## 💱 Câmbio

O câmbio é obtido automaticamente via **GOOGLEFINANCE** (mesmo dado que o Google usa). Para atualizar manualmente: **💼 Finanças → 🔄 Atualizar Câmbio**

---

## 📥 Importar Extrato

1. Exporte o extrato do seu banco como **CSV**
2. No menu: **💼 Finanças → 📥 Importar Extrato (CSV)**
3. Faça upload ou cole o conteúdo do CSV
4. Mapeie as colunas (data, descrição, valor)
5. Selecione a moeda e a conta
6. Clique em Importar

**Bancos testados:** Nubank, Inter, Wise, Revolut, Santander, Bradesco

**Para PDF:** Converta para CSV primeiro em [smallpdf.com](https://smallpdf.com) ou use Adobe Acrobat

---

## 🏠 Apartamento

- **Entrada paga:** R$ 14.700 (já pré-configurada)
- Adicione boletos via: **💼 Finanças → 🏠 Adicionar Boleto do Apartamento**
- Atualize o status de cada boleto diretamente na aba 🏠 Apartamento (Pendente / Pago / Vencido)
- O Dashboard mostra automaticamente o resumo

---

## 🏷️ Categorias

As categorias pré-configuradas são:

**Saídas:** Moradia, Apartamento, Alimentação, Transporte, Saúde, Contas, Lazer, Vestuário, Educação, Financeiro, Investimentos, Outros

**Entradas:** Receita (Salário, Venda de Ações, Conversão Recebida)

Para adicionar categorias: edite diretamente a aba **📁 Categorias**

---

## 💡 Dicas de Uso

- **Conversões de moeda:** Lance como Saída na moeda de origem (ex: GBP) e como Entrada na moeda de destino (BRL) com a categoria "Receita > Conversão Recebida"
- **Salário:** Lance como Entrada em EUR com categoria "Receita > Salário"
- **Venda de ações:** Lance como Entrada em GBP com categoria "Receita > Venda de Ações"
- **Câmbio:** Os valores em BRL e EUR são calculados automaticamente ao importar ou adicionar transações. Para recalcular todos: use **💼 Finanças → 🔄 Atualizar Câmbio** depois clique em Atualizar Dashboard

---

## 🔧 Trigger Automático (Opcional)

Para que o dashboard atualize automaticamente ao editar transações:

1. No Apps Script: **Editar → Gatilhos do projeto atual**
2. **+ Adicionar gatilho**
3. Função: `onEditTrigger` | Tipo: `Da planilha` | Evento: `Ao editar`
