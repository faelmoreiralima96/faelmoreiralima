#!/usr/bin/env python3
import argparse
import sys
from pathlib import Path
from typing import Dict, List, Optional, Tuple

import pandas as pd
from difflib import get_close_matches


EXPECTED_COLUMNS = [
    'DT Final',
    'Hora Final',
    'Ord.Producao',
    'Des.Operacao',
    'Nome Funcion',
]


def normalize_column_names(columns: List[str]) -> List[str]:
    normalized = []
    for name in columns:
        safe = name if isinstance(name, str) else str(name)
        safe = safe.strip().replace('\xa0', ' ')
        normalized.append(safe)
    return normalized


def map_expected_columns(df_columns: List[str], cutoff: float = 0.6) -> Dict[str, str]:
    mapping: Dict[str, str] = {}
    normalized_columns = normalize_column_names(df_columns)

    lower_to_original: Dict[str, str] = {col.lower(): col for col in normalized_columns}

    for expected in EXPECTED_COLUMNS:
        expected_lower = expected.lower()

        if expected_lower in lower_to_original:
            mapping[expected] = lower_to_original[expected_lower]
            continue

        match: List[str] = get_close_matches(expected, normalized_columns, n=1, cutoff=cutoff)
        if match:
            mapping[expected] = match[0]
        else:
            raise ValueError(f"Não foi possível localizar uma coluna semelhante a '{expected}'. Colunas disponíveis: {normalized_columns}")

    return mapping


def try_read_csv(file_path: Path, sep: Optional[str]) -> pd.DataFrame:
    encodings_to_try = ['utf-8', 'cp1252', 'latin1']
    last_error: Optional[Exception] = None

    for enc in encodings_to_try:
        try:
            if sep is None:
                df = pd.read_csv(file_path, sep=';', encoding=enc)
            else:
                df = pd.read_csv(file_path, sep=sep, encoding=enc)
            df.columns = normalize_column_names(list(df.columns))
            return df
        except Exception as e:  # noqa: BLE001
            last_error = e
            continue

    raise RuntimeError(f"Falha ao ler o arquivo '{file_path}': {last_error}")


def build_timestamp_column(df: pd.DataFrame, date_col: str, time_col: str) -> pd.Series:
    combined = df[date_col].astype(str).str.strip() + ' ' + df[time_col].astype(str).str.strip()

    for fmt in ['%d/%m/%Y %H:%M', '%d/%m/%Y %H:%M:%S']:
        ts = pd.to_datetime(combined, errors='coerce', format=fmt)
        if ts.notna().mean() > 0.95:
            return ts

    ts = pd.to_datetime(combined, errors='coerce', dayfirst=True, infer_datetime_format=False)
    return ts


def compute_last_appointments(
    df: pd.DataFrame,
    mapping: Dict[str, str],
) -> pd.DataFrame:
    order_col = mapping['Ord.Producao']

    df_sorted = df.sort_values(by=[order_col, 'Timestamp Final'], kind='stable')

    idx = df_sorted.groupby(order_col)['Timestamp Final'].idxmax()
    result = df_sorted.loc[idx].copy()

    result.sort_values(by=order_col, inplace=True, kind='stable')

    output_columns = [
        mapping['Ord.Producao'],
        mapping['Des.Operacao'],
        mapping['Nome Funcion'],
        mapping['DT Final'],
        mapping['Hora Final'],
    ]

    return result[output_columns]


def run(input_path: Path, output_path: Path, sep: Optional[str], cutoff: float) -> Tuple[pd.DataFrame, Dict[str, str]]:
    if not input_path.exists():
        raise FileNotFoundError(f"Arquivo não encontrado: {input_path}")

    df = try_read_csv(input_path, sep)

    mapping = map_expected_columns(list(df.columns), cutoff=cutoff)

    df['Timestamp Final'] = build_timestamp_column(
        df,
        date_col=mapping['DT Final'],
        time_col=mapping['Hora Final'],
    )

    df = df[df['Timestamp Final'].notna()].copy()

    result = compute_last_appointments(df, mapping)

    output_path.parent.mkdir(parents=True, exist_ok=True)
    result.to_excel(output_path, index=False)

    return result, mapping


def parse_args(argv: Optional[List[str]] = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description=(
            "Extrai o último apontamento de cada Ordem de Produção a partir de um CSV, "
            "faz correspondência inteligente de colunas e exporta para Excel."
        )
    )
    parser.add_argument(
        '-i', '--input',
        type=Path,
        default=Path('SH6.csv'),
        help="Caminho para o arquivo CSV de entrada (padrão: SH6.csv)",
    )
    parser.add_argument(
        '-o', '--output',
        type=Path,
        default=Path('ultimo_apontamento.xlsx'),
        help="Caminho para o arquivo Excel de saída (padrão: ultimo_apontamento.xlsx)",
    )
    parser.add_argument(
        '--sep',
        type=str,
        default=';',
        help="Separador de colunas no CSV (padrão: ';')",
    )
    parser.add_argument(
        '--cutoff',
        type=float,
        default=0.6,
        help="Sensibilidade para casar nomes de colunas (0 a 1, padrão: 0.6)",
    )

    return parser.parse_args(argv)


def main(argv: Optional[List[str]] = None) -> int:
    args = parse_args(argv)

    try:
        result, mapping = run(
            input_path=args.input,
            output_path=args.output,
            sep=args.sep,
            cutoff=args.cutoff,
        )
    except FileNotFoundError as e:
        print(str(e))
        print("Coloque o arquivo no caminho indicado ou informe com --input.")
        return 2
    except Exception as e:  # noqa: BLE001
        print(f"Erro: {e}")
        return 1

    print("\nColunas mapeadas:")
    for expected, found in mapping.items():
        print(f"- {expected} -> {found}")

    print("\nÚltimo Apontamento de Cada Ordem de Produção:")
    with pd.option_context('display.max_columns', None, 'display.width', 200):
        print(result)

    print(f"\nArquivo Excel gerado com sucesso em: {args.output}")
    return 0


if __name__ == '__main__':
    sys.exit(main())