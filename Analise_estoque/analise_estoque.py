import pandas as pd

FILE_PATH = "simecr57.xlsx"
COLUNA_ARMAZEM = "Local"
COLUNA_VALOR = "(D)Custo Total"
COLUNA_GRUPO = "Grupo"

ARMAZENS_PARA_MANTER = [22, 40, 41, 42, 43, 44, 45, 46, 47, 48, 49, 98]

GRUPOS_SOBRESSALENTES = (
    [3005, 3013, 3017, 3024, 4002, 4004]
    + list(range(4006, 4037))
    + list(range(4038, 4043))
)

CATEGORIAS = [
    {"nome": "Cal", "grupos": [2001], "armazens": [42]},
    {"nome": "Ferroligas", "grupos": [2002], "armazens": [42]},
    {"nome": "Carburantes", "grupos": [2003], "armazens": [42]},
    {"nome": "Desoxidantes", "grupos": [2004], "armazens": [42]},
    {"nome": "Eletrodos", "grupos": [2005], "armazens": [22, 48]},
    {"nome": "Lingoteiras", "grupos": [3014], "armazens": [41, 98]},
    {"nome": "Cilindros", "grupos": [3011, 3012], "armazens": [43]},
    {
        "nome": "Sobressalentes",
        "grupos": GRUPOS_SOBRESSALENTES,
        "armazens": [22, 40, 41, 45, 46, 98],
    },
    {"nome": "Uniformes", "grupos": [4003], "armazens": [40, 41, 45, 98]},
    {"nome": "Epi", "grupos": [4037], "armazens": [40, 98]},
    {
        "nome": "Embalagens",
        "grupos": list(range(5001, 5005)),
        "armazens": [40, 41, 45, 98],
    },
    {"nome": "Gases", "grupos": [3001, 4001], "armazens": [44]},
    {"nome": "Lubrificantes", "grupos": [3022, 4005], "armazens": [40, 47, 98]},
    {
        "nome": "Refratarios",
        "grupos": [
            3003,
            3004,
            3006,
            3007,
            3008,
            3009,
            3010,
            3015,
            3018,
            3019,
            3025,
            4044,
        ],
        "armazens": [49],
    },
]


def analisar_estoque(file_path):
    try:
        df = pd.read_excel(file_path)
    except FileNotFoundError:
        print(f"ERRO: O arquivo '{file_path}' não foi encontrado.")
        return

    # Filtra somente os armazéns que queremos manter
    df = df[df[COLUNA_ARMAZEM].isin(ARMAZENS_PARA_MANTER)]

    print(f"\nArquivo: {file_path}")
    print("=" * 45)

    total_geral = 0

    for categoria in CATEGORIAS:
        filtro = df[COLUNA_GRUPO].isin(categoria["grupos"]) & df[COLUNA_ARMAZEM].isin(
            categoria["armazens"]
        )
        valor = df.loc[filtro, COLUNA_VALOR].sum()
        total_geral += valor
        print(f"{categoria['nome']:<20} R$ {valor:>15,.2f}")

    print("=" * 45)
    print(f"{'TOTAL GERAL':<20} R$ {total_geral:>15,.2f}")


if __name__ == "__main__":
    analisar_estoque(FILE_PATH)
