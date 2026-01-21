import pandas as pd
import re
import os

# ===================== FUNÇÕES UTILITÁRIAS =====================

def formatar_valor(v):
    if pd.isna(v) or v == "":
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    try:
        s = re.sub(r'[^0-9,\.\-]', '', str(v))
        if not s:
            return 0.0
        if ',' in s and '.' in s:
            s = s.replace('.', '').replace(',', '.')
        elif ',' in s:
            s = s.replace(',', '.')
        valor = float(s)
        return valor if abs(valor) < 100000 else 0.0
    except:
        return 0.0


def extrair_data(linha):
    for c in linha:
        if re.search(r'\d{2}/\d{2}/\d{2,4}', str(c)):
            return str(c)
    return ""


def extrair_descricao(linha):
    for c in linha:
        txt = str(c).strip()
        if txt and not re.search(r'\d{2}/\d{2}/\d{2,4}', txt):
            if formatar_valor(txt) == 0:
                return txt
    return ""


# ===================== PROCESSAMENTO =====================

def processar_arquivo(caminho, banco):

    if not os.path.exists(caminho):
        print(f"Arquivo não encontrado: {caminho}")
        return pd.DataFrame()

    try:
        nome = caminho.lower()

        # -------- LEITURA --------
        if nome.endswith(('.xls', '.xlsx')):
            df = pd.read_excel(caminho, skiprows=8 if 'itau' in nome else 0)

        elif nome.endswith('.csv') and 'bradesco' in nome:
            df = pd.read_csv(caminho, sep=';', encoding='latin-1')

        else:
            df = pd.read_csv(caminho, sep=None, engine='python',
                             encoding='latin-1', on_bad_lines='skip')

        dados = []

        # -------- EXTRAÇÃO --------
        for _, linha in df.iterrows():

            data = extrair_data(linha.values)
            descricao = extrair_descricao(linha.values)
            valor = 0.0

            # Prioridade: colunas nomeadas
            for col in linha.index:
                col_l = str(col).lower()
                if col_l in ['valor', 'debito', 'débito']:
                    valor = -abs(formatar_valor(linha[col]))
                    break
                if col_l in ['credito', 'crédito']:
                    valor = abs(formatar_valor(linha[col]))
                    break

            # Fallback: busca nas colunas finais
            if valor == 0:
                for c in reversed(linha.values):
                    v = formatar_valor(c)
                    if v != 0:
                        valor = v
                        break

            # Cartão = sempre gasto
            if 'cartao' in nome:
                valor = -abs(valor)

            if data and valor != 0:
                dados.append([data, descricao, valor, banco])

        return pd.DataFrame(dados, columns=['Data', 'Descricao', 'Valor', 'Origem'])

    except Exception as e:
        print(f"Erro em {caminho}: {e}")
        return pd.DataFrame()


# ===================== EXECUÇÃO =====================

print("\n" + "=" * 50)
print("   CONSOLIDADOR DE EXTRATOS BANCÁRIOS   ")
print("=" * 50)

df_itau  = processar_arquivo('extrato_itau.xls', 'Itaú')
df_brad  = processar_arquivo('extrato_bradesco.csv', 'Bradesco')
df_cart  = processar_arquivo('fatura_cartao.csv', 'Cartão')

final = pd.concat([df_itau, df_brad, df_cart], ignore_index=True)

if final.empty:
    print("Nenhum lançamento encontrado.")
    exit()

final['Tipo'] = final['Valor'].apply(lambda x: 'RECEBIDO' if x > 0 else 'PAGO')
final['Data'] = pd.to_datetime(final['Data'], dayfirst=True, errors='coerce')
final = final.dropna(subset=['Data']).sort_values('Data', ascending=False)
final['Data'] = final['Data'].dt.strftime('%d/%m/%Y')

try:
    with pd.ExcelWriter('Relatorio_Consolidado_Frete.xlsx') as writer:
        final.to_excel(writer, sheet_name='Lancamentos', index=False)

        resumo = (
            final.groupby(['Origem', 'Tipo'])['Valor']
            .sum().reset_index()
        )
        resumo.to_excel(writer, sheet_name='Resumo', index=False)

    print(f"SUCESSO! {len(final)} lançamentos consolidados.")
    os.startfile('Relatorio_Consolidado_Frete.xlsx')

except PermissionError:
    print("Feche o Excel antes de rodar novamente.")
