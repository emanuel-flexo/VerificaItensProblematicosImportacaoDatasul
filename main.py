import argparse
import re
import unicodedata
import pandas as pd


# PLANILHA MAIOR 30 -> ITENS PROBLEMATICOS
# PLANILHA MENOR 30 -> ITENS NAO PROBLEMATICOS
# verificar tambem se a classificacao fiscal é 9012100  .  no datasul esta como 09012100 . no excel é necessario adicionar '0 no inicio para manter os zeros a esquerda







def norm(s: str) -> str:
    s = str(s).strip().lower()
    s = "".join(ch for ch in unicodedata.normalize("NFKD", s) if not unicodedata.combining(ch))
    s = re.sub(r"\s+", "", s)
    return s


def split_workbook(
    input_path: str,
    out_ok: str,
    out_bad_desc: str,
    out_item_with_e: str,
    out_item_len_short: str,
    max_len: int = 30,
) -> None:
    desc_targets = {norm("Descrição-2"), norm("Descricao-2"), norm("Descrição-2 ")}
    item_target_norm = norm("Item")

    xl = pd.ExcelFile(input_path)
    processed_any_desc = False
    tamanho_planilha_original = 0

    dfs_ok = {}
    dfs_bad_desc = {}
    dfs_item_with_e = {}
    dfs_item_len_short = {}

    for sheet in xl.sheet_names:
        df = xl.parse(sheet)
        tamanho_planilha_original += len(df)
        col_map = {c: norm(c) for c in df.columns}

        # --- Identificação de colunas ---
        desc_col = next((c for c, n in col_map.items() if n in desc_targets), None)
        item_col = next((c for c, n in col_map.items() if n == item_target_norm), None)

        # --- Criação de máscaras para problemas ---
        mask_bad_desc = pd.Series(False, index=df.index)
        if desc_col:
            processed_any_desc = True
            s = df[desc_col].fillna("").astype(str)
            mask_bad_desc = s.str.len() > max_len

        mask_item_with_e = pd.Series(False, index=df.index)
        mask_item_len_short = pd.Series(False, index=df.index)
        if item_col:
            item_series = df[item_col].fillna("").astype(str)
            mask_item_with_e = item_series.str.contains("E", case=False, na=False)
            mask_item_len_short = item_series.str.len() < 6

        # Itens OK são aqueles que não caem em NENHUMA condição de problema
        ok_mask = ~(mask_bad_desc | mask_item_with_e | mask_item_len_short)

        if not df[ok_mask].empty:
            dfs_ok[sheet] = df[ok_mask]
        if not df[mask_bad_desc].empty:
            dfs_bad_desc[sheet] = df[mask_bad_desc]
        if not df[mask_item_with_e].empty:
            dfs_item_with_e[sheet] = df[mask_item_with_e]
        if not df[mask_item_len_short].empty:
            dfs_item_len_short[sheet] = df[mask_item_len_short]

    # --- Escrita nos arquivos Excel ---
    if dfs_ok:
        with pd.ExcelWriter(out_ok) as writer:
            for sheet_name, df_sheet in dfs_ok.items():
                df_sheet.to_excel(writer, sheet_name=sheet_name, index=False)
    if dfs_bad_desc:
        with pd.ExcelWriter(out_bad_desc) as writer:
            for sheet_name, df_sheet in dfs_bad_desc.items():
                df_sheet.to_excel(writer, sheet_name=sheet_name, index=False)
    if dfs_item_with_e:
        with pd.ExcelWriter(out_item_with_e) as writer:
            for sheet_name, df_sheet in dfs_item_with_e.items():
                df_sheet.to_excel(writer, sheet_name=sheet_name, index=False)
    if dfs_item_len_short:
        with pd.ExcelWriter(out_item_len_short) as writer:
            for sheet_name, df_sheet in dfs_item_len_short.items():
                df_sheet.to_excel(writer, sheet_name=sheet_name, index=False)

    counts_by_output = {
        out_ok: sum(len(df) for df in dfs_ok.values()),
        out_bad_desc: sum(len(df) for df in dfs_bad_desc.values()),
        out_item_with_e: sum(len(df) for df in dfs_item_with_e.values()),
        out_item_len_short: sum(len(df) for df in dfs_item_len_short.values()),
    }
    total_items_counted = sum(counts_by_output.values())

    print("tamanho planilha original:", tamanho_planilha_original)
    print("tamanho total itens contados:", total_items_counted)
    for arquivo, quantidade in counts_by_output.items():
        print(f"  - {arquivo}: {quantidade}")

    if total_items_counted == tamanho_planilha_original:
        print("Confirmação concluída: Todos os itens estão presentes nas diferentes planilhas.")
    else:
        print(
            "Aviso: A contagem de itens não corresponde entre a planilha original e as planilhas divididas."
        )

    if not processed_any_desc:
        print('Aviso: Nenhuma aba contém a coluna "Descrição-2".')


def main():
    entrada = "lista_tab_item_080126_to_pcp.xlsx"
    split_workbook(
        entrada,
        out_ok="1_planilha_itens_ok.xlsx",
        out_bad_desc="2_planilha_descricao_maior_30.xlsx",
        out_item_with_e="3_planilha_item_contem_E.xlsx",
        out_item_len_short="4_planilha_item_menor_6_char.xlsx",
        max_len=30,
    )


if __name__ == "__main__":
    main()