from __future__ import annotations

from datetime import date, datetime, timedelta
from pathlib import Path
from typing import Dict, List, Optional

from openpyxl import Workbook, load_workbook


APP_NAME = "Control de Lineas de Produccion"
APP_VERSION = "1.0.0"
APP_BUILD = "20260530.1"
APP_AUTHOR = "biM"
APP_REPOSITORY = "https://github.com/edilsonbim"

ARQUIVO_EXCEL = Path("funcionarios.xlsx")
PASTA_DOCX = Path("listas_producao")
ABA_FUNCIONARIOS = "Funcionarios"
ABA_ALOCACOES = "Alocacoes"
TOTAL_LINHAS = 5
LINHAS_COM_MINIMO_HOMENS = {1, 2, 3}
MINIMO_HOMENS = 2
TAREFAS_HOMENS = ("Echar", "Recojer")
TAREFA_PRODUCAO = "Preparar"
TAREFA_OUTRA_SESSAO = "Outra sessao"
DATA_INICIO_ROTACAO = date(2026, 1, 5)
DIAS_SEMANA = {
    1: "lunes",
    2: "martes",
    3: "miercoles",
    4: "jueves",
    5: "viernes",
    6: "sabado",
    7: "domingo",
}
FOLGAS_POR_SEMANA = {
    1: {
        1: {"martes", "domingo"},
        2: {"sabado", "domingo"},
        3: {"miercoles", "domingo"},
        4: {"sabado", "domingo"},
    },
    2: {
        2: {"martes", "domingo"},
        3: {"sabado", "domingo"},
        4: {"miercoles", "domingo"},
        1: {"sabado", "domingo"},
    },
    3: {
        3: {"martes", "domingo"},
        4: {"sabado", "domingo"},
        1: {"miercoles", "domingo"},
        2: {"sabado", "domingo"},
    },
    4: {
        4: {"martes", "domingo"},
        1: {"sabado", "domingo"},
        2: {"miercoles", "domingo"},
        3: {"sabado", "domingo"},
    },
}


Funcionario = Dict[str, object]


def criar_planilha_se_necessario() -> None:
    if ARQUIVO_EXCEL.exists():
        return

    wb = Workbook()
    ws = wb.active
    ws.title = ABA_FUNCIONARIOS
    ws.append(["ID", "Nome", "Sexo", "GrupoFolga", "OperadorEmpilhadeira", "UltimaLinha"])

    ws_alocacoes = wb.create_sheet(ABA_ALOCACOES)
    ws_alocacoes.append(["DataHora", "DataProducao", "Linha", "FuncionarioID", "Nome", "Sexo", "Tarefa"])

    wb.save(ARQUIVO_EXCEL)


def abrir_planilha():
    criar_planilha_se_necessario()
    return load_workbook(ARQUIVO_EXCEL)


def garantir_colunas_funcionarios(ws) -> None:
    if ws.cell(row=1, column=4).value != "GrupoFolga":
        ws.insert_cols(4)
        ws.cell(row=1, column=4).value = "GrupoFolga"

        for linha in range(2, ws.max_row + 1):
            ws.cell(row=linha, column=4).value = ((linha - 2) % 4) + 1

    if ws.cell(row=1, column=5).value != "OperadorEmpilhadeira":
        ws.insert_cols(5)
        ws.cell(row=1, column=5).value = "OperadorEmpilhadeira"

        for linha in range(2, ws.max_row + 1):
            ws.cell(row=linha, column=5).value = "N"

    ws.cell(row=1, column=1).value = "ID"
    ws.cell(row=1, column=2).value = "Nome"
    ws.cell(row=1, column=3).value = "Sexo"
    ws.cell(row=1, column=4).value = "GrupoFolga"
    ws.cell(row=1, column=5).value = "OperadorEmpilhadeira"
    ws.cell(row=1, column=6).value = "UltimaLinha"


def garantir_colunas_alocacoes(ws) -> None:
    headers = [ws.cell(row=1, column=col).value for col in range(1, ws.max_column + 1)]
    if "DataProducao" not in headers:
        ws.insert_cols(2)

    colunas = ["DataHora", "DataProducao", "Linha", "FuncionarioID", "Nome", "Sexo", "Tarefa"]
    for coluna, nome in enumerate(colunas, start=1):
        ws.cell(row=1, column=coluna).value = nome


def normalizar_sexo(valor: str) -> Optional[str]:
    texto = valor.strip().upper()

    if texto in {"M", "H", "HOMEM", "MASCULINO"}:
        return "M"

    if texto in {"F", "MULHER", "FEMININO"}:
        return "F"

    return None


def proximo_id(ws) -> int:
    maior_id = 0

    for linha in ws.iter_rows(min_row=2, values_only=True):
        funcionario_id = linha[0]
        if isinstance(funcionario_id, int):
            maior_id = max(maior_id, funcionario_id)

    return maior_id + 1


def cadastrar_funcionario() -> None:
    nome = input("Nome do funcionario: ").strip()
    if not nome:
        print("Nome invalido.")
        return

    sexo = normalizar_sexo(input("Sexo [M/F]: "))
    if sexo is None:
        print("Sexo invalido. Use M para homem ou F para mulher.")
        return

    try:
        grupo_folga = int(input("Grupo de folga [1/2/3/4]: "))
    except ValueError:
        print("Grupo de folga invalido. Use 1, 2, 3 ou 4.")
        return

    if grupo_folga not in {1, 2, 3, 4}:
        print("Grupo de folga invalido. Use 1, 2, 3 ou 4.")
        return

    operador_empilhadeira = input("Operador de empilhadeira? [S/N]: ").strip().upper()
    if operador_empilhadeira not in {"S", "N"}:
        print("Resposta invalida. Use S ou N.")
        return

    wb = abrir_planilha()
    ws = wb[ABA_FUNCIONARIOS]
    garantir_colunas_funcionarios(ws)
    funcionario_id = proximo_id(ws)

    ws.append([funcionario_id, nome, sexo, grupo_folga, operador_empilhadeira, 0])
    wb.save(ARQUIVO_EXCEL)

    print(f"Funcionario cadastrado com ID {funcionario_id}.")


def carregar_funcionarios() -> List[Funcionario]:
    wb = abrir_planilha()
    ws = wb[ABA_FUNCIONARIOS]
    garantir_colunas_funcionarios(ws)
    wb.save(ARQUIVO_EXCEL)
    funcionarios: List[Funcionario] = []

    for linha_excel, linha in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        funcionario_id, nome, sexo, grupo_folga, operador_empilhadeira, ultima_linha = linha[:6]

        if not funcionario_id or not nome or not sexo:
            continue

        grupo_folga = int(grupo_folga or 1)
        if grupo_folga not in {1, 2, 3, 4}:
            grupo_folga = 1

        funcionarios.append(
            {
                "linha_excel": linha_excel,
                "id": int(funcionario_id),
                "nome": str(nome),
                "sexo": str(sexo).upper(),
                "grupo_folga": grupo_folga,
                "operador_empilhadeira": str(operador_empilhadeira or "N").upper() == "S",
                "ultima_linha": int(ultima_linha or 0),
            }
        )

    return funcionarios


def listar_funcionarios() -> None:
    funcionarios = carregar_funcionarios()

    if not funcionarios:
        print("Nenhum funcionario cadastrado.")
        return

    print("\nFuncionarios cadastrados:")
    for funcionario in funcionarios:
        ultima = funcionario["ultima_linha"]
        ultima_texto = "nenhuma" if ultima == 0 else f"linha {ultima}"
        print(
            f'ID {funcionario["id"]}: {funcionario["nome"]} '
            f'| Sexo: {funcionario["sexo"]} '
            f'| Grupo folga: {funcionario["grupo_folga"]} '
            f'| Empilhadeira: {"S" if funcionario["operador_empilhadeira"] else "N"} '
            f'| Ultima: {ultima_texto}'
        )


def remover_funcionario() -> None:
    funcionarios = carregar_funcionarios()

    if not funcionarios:
        print("Nenhum funcionario cadastrado.")
        return

    listar_funcionarios()

    try:
        funcionario_id = int(input("Digite o ID do funcionario para remover: "))
    except ValueError:
        print("ID invalido.")
        return

    funcionario = next(
        (item for item in funcionarios if int(item["id"]) == funcionario_id),
        None,
    )
    if funcionario is None:
        print("Funcionario nao encontrado.")
        return

    confirmar = input(f'Remover "{funcionario["nome"]}"? [S/N]: ').strip().upper()
    if confirmar != "S":
        print("Remocao cancelada.")
        return

    wb = abrir_planilha()
    ws = wb[ABA_FUNCIONARIOS]
    garantir_colunas_funcionarios(ws)
    ws.delete_rows(int(funcionario["linha_excel"]), 1)
    wb.save(ARQUIVO_EXCEL)

    print("Funcionario removido.")


def ler_data_producao() -> Optional[date]:
    texto = input("Data da producao [dd/mm/aaaa] ou Enter para hoje: ").strip()

    if not texto:
        return date.today()

    try:
        return datetime.strptime(texto, "%d/%m/%Y").date()
    except ValueError:
        print("Data invalida. Use o formato dd/mm/aaaa.")
        return None


def calcular_semana_rotacao(data_producao: date) -> int:
    dias = (data_producao - DATA_INICIO_ROTACAO).days
    semanas_passadas = dias // 7
    return (semanas_passadas % 4) + 1


def obter_dia_semana(data_producao: date) -> str:
    return DIAS_SEMANA[data_producao.isoweekday()]


def ler_semana_rotacao() -> Optional[int]:
    try:
        semana = int(input("Semana da rotacao [1/2/3/4]: "))
    except ValueError:
        print("Semana invalida. Use 1, 2, 3 ou 4.")
        return None

    if semana not in FOLGAS_POR_SEMANA:
        print("Semana invalida. Use 1, 2, 3 ou 4.")
        return None

    return semana


def ler_dia_semana() -> Optional[str]:
    print("Dia da semana:")
    for numero, nome in DIAS_SEMANA.items():
        print(f"{numero} - {nome}")

    try:
        dia_numero = int(input("Escolha o dia [1-7]: "))
    except ValueError:
        print("Dia invalido. Use um numero de 1 a 7.")
        return None

    dia = DIAS_SEMANA.get(dia_numero)
    if dia is None:
        print("Dia invalido. Use um numero de 1 a 7.")
        return None

    return dia


def funcionario_esta_de_folga(funcionario: Funcionario, semana: int, dia: str) -> bool:
    grupo = int(funcionario["grupo_folga"])
    return dia in FOLGAS_POR_SEMANA[semana][grupo]


def filtrar_funcionarios_disponiveis(
    funcionarios: List[Funcionario],
    semana: int,
    dia: str,
) -> List[Funcionario]:
    return [
        funcionario
        for funcionario in funcionarios
        if not funcionario_esta_de_folga(funcionario, semana, dia)
    ]


def ler_quantidade_empilhadeiras(total_operadores: int) -> Optional[int]:
    try:
        quantidade = int(input("Quantas empilhadeiras vao ser usadas? "))
    except ValueError:
        print("Digite apenas numeros inteiros.")
        return None

    if quantidade < 0:
        print("A quantidade de empilhadeiras nao pode ser negativa.")
        return None

    return quantidade


def parse_data_historico(valor) -> Optional[date]:
    if isinstance(valor, datetime):
        return valor.date()

    if isinstance(valor, date):
        return valor

    if not valor:
        return None

    texto = str(valor).strip()
    for formato in ("%Y-%m-%d", "%Y-%m-%d %H:%M:%S", "%d/%m/%Y", "%d/%m/%Y %H:%M"):
        try:
            return datetime.strptime(texto, formato).date()
        except ValueError:
            pass

    return None


def carregar_historico_30_dias(data_producao: date) -> Dict[int, Dict[str, int]]:
    wb = abrir_planilha()
    ws = wb[ABA_ALOCACOES]
    garantir_colunas_alocacoes(ws)
    wb.save(ARQUIVO_EXCEL)

    headers = [ws.cell(row=1, column=col).value for col in range(1, ws.max_column + 1)]
    indice = {nome: pos for pos, nome in enumerate(headers)}
    inicio = data_producao - timedelta(days=30)
    historico: Dict[int, Dict[str, int]] = {}

    for linha in ws.iter_rows(min_row=2, values_only=True):
        funcionario_id = linha[indice["FuncionarioID"]] if "FuncionarioID" in indice else None
        tarefa = linha[indice["Tarefa"]] if "Tarefa" in indice else None

        if not funcionario_id or not tarefa:
            continue

        data_valor = None
        if "DataProducao" in indice:
            data_valor = linha[indice["DataProducao"]]
        if not data_valor and "DataHora" in indice:
            data_valor = linha[indice["DataHora"]]

        data_registro = parse_data_historico(data_valor)
        if data_registro is None or data_registro < inicio or data_registro >= data_producao:
            continue

        funcionario_id = int(funcionario_id)
        tarefa = str(tarefa)
        registro = historico.setdefault(
            funcionario_id,
            {
                "empilhadeira": 0,
                "tarefa_homem": 0,
                "preparar": 0,
                "linhas": {},
            },
        )

        if tarefa == "Empilhadeira":
            registro["empilhadeira"] += 1
        elif tarefa in TAREFAS_HOMENS or tarefa == TAREFA_OUTRA_SESSAO:
            registro["tarefa_homem"] += 1
        elif tarefa in {TAREFA_PRODUCAO, "Preparar"}:
            registro["preparar"] += 1

        if "Linha" in indice:
            linha_producao = linha[indice["Linha"]]
            if isinstance(linha_producao, int):
                linhas = registro["linhas"]
                linhas[linha_producao] = linhas.get(linha_producao, 0) + 1

    return historico


def ler_total_disponivel(total_cadastrado: int) -> Optional[int]:
    try:
        total_disponivel = int(input("Quantos funcionarios estao disponiveis hoje? "))
    except ValueError:
        print("Digite apenas numeros inteiros.")
        return None

    if total_disponivel < 0:
        print("O total disponivel nao pode ser negativo.")
        return None

    if total_disponivel > total_cadastrado:
        print(
            f"Existem apenas {total_cadastrado} funcionarios cadastrados. "
            "Cadastre mais funcionarios ou informe um total menor."
        )
        return None

    return total_disponivel


def ler_quantidades_por_linha(total_disponivel: int) -> Optional[Dict[int, int]]:
    quantidades: Dict[int, int] = {}
    saldo = total_disponivel

    for linha in range(1, TOTAL_LINHAS + 1):
        while True:
            print(f"Funcionarios restantes para distribuir: {saldo}")

            try:
                quantidade = int(input(f"Quantas pessoas na linha {linha}? "))
            except ValueError:
                print("Digite apenas numeros inteiros.")
                continue

            if quantidade < 0:
                print("A quantidade nao pode ser negativa.")
                continue

            if quantidade > saldo:
                print(f"A linha {linha} nao pode receber {quantidade}. Restam apenas {saldo}.")
                continue

            if linha in LINHAS_COM_MINIMO_HOMENS and quantidade < MINIMO_HOMENS:
                print(f"A linha {linha} precisa ter pelo menos {MINIMO_HOMENS} pessoas.")
                continue

            break

        quantidades[linha] = quantidade
        saldo -= quantidade

    if saldo > 0:
        print(f"Aviso: {saldo} funcionario(s) disponivel(is) nao foram distribuidos.")

    return quantidades


def montar_vagas(quantidades: Dict[int, int]) -> List[Dict[str, object]]:
    vagas: List[Dict[str, object]] = []

    for linha in LINHAS_COM_MINIMO_HOMENS:
        for _ in range(MINIMO_HOMENS):
            vagas.append({"linha": linha, "sexo_obrigatorio": "M"})

    for linha in range(1, TOTAL_LINHAS + 1):
        vagas_restantes = quantidades[linha]
        if linha in LINHAS_COM_MINIMO_HOMENS:
            vagas_restantes -= MINIMO_HOMENS

        for _ in range(vagas_restantes):
            vagas.append({"linha": linha, "sexo_obrigatorio": None})

    return vagas


def gerar_alocacao(
    funcionarios: List[Funcionario],
    quantidades: Dict[int, int],
    historico: Dict[int, Dict[str, int]],
) -> Optional[Dict[int, List[Funcionario]]]:
    usados = set()
    resultado: Dict[int, List[Funcionario]] = {linha: [] for linha in range(1, TOTAL_LINHAS + 1)}

    candidatos_ordenados = sorted(
        funcionarios,
        key=lambda item: (item["ultima_linha"], str(item["nome"]).lower()),
    )

    def escolher_funcionario(linha: int, sexo_preferido: Optional[str] = None) -> Optional[Funcionario]:
        candidatos_validos = []

        for funcionario in candidatos_ordenados:
            if int(funcionario["id"]) in usados:
                continue

            candidatos_validos.append(funcionario)

        if not candidatos_validos:
            return None

        candidatos_validos.sort(
            key=lambda item: (
                sexo_preferido is not None and item["sexo"] != sexo_preferido,
                int(item["ultima_linha"]) == linha,
                historico.get(int(item["id"]), {}).get("linhas", {}).get(linha, 0),
                historico.get(int(item["id"]), {}).get("tarefa_homem", 0)
                if sexo_preferido == "M" and item["sexo"] == "F"
                else 0,
                str(item["nome"]).lower(),
            )
        )

        return candidatos_validos[0]

    for _ in range(MINIMO_HOMENS):
        for linha in sorted(LINHAS_COM_MINIMO_HOMENS):
            funcionario = escolher_funcionario(linha, "M")
            if funcionario is None:
                print(f"Nao ha funcionarios suficientes para a linha {linha}.")
                return None

            usados.add(int(funcionario["id"]))
            resultado[linha].append(funcionario)

    for linha in range(1, TOTAL_LINHAS + 1):
        while len(resultado[linha]) < quantidades[linha]:
            funcionario = escolher_funcionario(linha, "F")
            if funcionario is None:
                print(f"Nao ha funcionarios suficientes para a linha {linha}.")
                return None

            usados.add(int(funcionario["id"]))
            resultado[linha].append(funcionario)

    return resultado


def validar_capacidade(
    funcionarios: List[Funcionario],
    quantidades: Dict[int, int],
    total_disponivel: int,
) -> bool:
    total_necessario = sum(quantidades.values())
    total_funcionarios = len(funcionarios)

    if total_necessario > total_disponivel:
        print(
            f"Faltam funcionarios disponiveis: precisa de {total_necessario}, "
            f"mas foram informados {total_disponivel}."
        )
        return False

    if total_necessario > total_funcionarios:
        print(f"Faltam funcionarios: precisa de {total_necessario}, mas existem {total_funcionarios}.")
        return False

    return True


def gerar_tarefas_alocacao(
    alocacao: Dict[int, List[Funcionario]],
    historico: Dict[int, Dict[str, int]],
) -> Dict[int, str]:
    tarefas: Dict[int, str] = {}

    def ordenar_para_tarefa_homem(funcionarios: List[Funcionario]) -> List[Funcionario]:
        return sorted(
            funcionarios,
            key=lambda funcionario: (
                historico.get(int(funcionario["id"]), {}).get("tarefa_homem", 0),
                str(funcionario["nome"]).lower(),
            ),
        )

    for linha in range(1, TOTAL_LINHAS + 1):
        funcionarios_linha = list(alocacao[linha])

        if linha not in LINHAS_COM_MINIMO_HOMENS:
            for funcionario in funcionarios_linha:
                tarefas[int(funcionario["id"])] = TAREFA_PRODUCAO
            continue

        homens = ordenar_para_tarefa_homem(
            [funcionario for funcionario in funcionarios_linha if funcionario["sexo"] == "M"]
        )
        mulheres = ordenar_para_tarefa_homem(
            [funcionario for funcionario in funcionarios_linha if funcionario["sexo"] == "F"]
        )

        if homens:
            funcionario_echar = homens.pop(0)
            tarefas[int(funcionario_echar["id"])] = "Echar"

        if homens:
            funcionario_recojer = homens.pop(0)
            tarefas[int(funcionario_recojer["id"])] = "Recojer"
        elif mulheres:
            funcionario_recojer = mulheres.pop(0)
            tarefas[int(funcionario_recojer["id"])] = "Recojer"

        for funcionario in funcionarios_linha:
            funcionario_id = int(funcionario["id"])
            if funcionario_id not in tarefas:
                tarefas[funcionario_id] = TAREFA_PRODUCAO

    return tarefas


def escolher_operadores_empilhadeira(
    funcionarios: List[Funcionario],
    quantidade: int,
    historico: Dict[int, Dict[str, int]],
) -> List[Funcionario]:
    operadores = [
        funcionario
        for funcionario in funcionarios
        if funcionario["operador_empilhadeira"]
    ]
    operadores.sort(
        key=lambda funcionario: (
            historico.get(int(funcionario["id"]), {}).get("empilhadeira", 0),
            str(funcionario["nome"]).lower(),
        )
    )

    return operadores[:quantidade]


def ordenar_operadores_empilhadeira(
    funcionarios: List[Funcionario],
    historico: Dict[int, Dict[str, int]],
) -> List[Funcionario]:
    operadores = [
        funcionario
        for funcionario in funcionarios
        if funcionario["operador_empilhadeira"]
    ]
    operadores.sort(
        key=lambda funcionario: (
            historico.get(int(funcionario["id"]), {}).get("empilhadeira", 0),
            str(funcionario["nome"]).lower(),
        )
    )
    return operadores


def escolher_empilhadeiras_interativo(
    operadores_disponiveis: List[Funcionario],
    quantidade: int,
    historico: Dict[int, Dict[str, int]],
) -> List[Dict[str, object]]:
    operadores_ordenados = ordenar_operadores_empilhadeira(operadores_disponiveis, historico)
    escolhidos: List[Dict[str, object]] = []
    ids_escolhidos = set()

    for numero_empilhadeira in range(1, quantidade + 1):
        print(f"\nEscolha o operador da empilhadeira {numero_empilhadeira}:")
        print("0 - Llamar de otra seccion")

        opcoes = [
            operador
            for operador in operadores_ordenados
            if int(operador["id"]) not in ids_escolhidos
        ]

        for indice, operador in enumerate(opcoes, start=1):
            print(f'{indice} - {operador["nome"]} ({operador["sexo"]})')

        try:
            escolha = int(input("Opcao: "))
        except ValueError:
            print("Opcao invalida.")
            return []

        if escolha == 0:
            escolhidos.append(
                {
                    "externo": True,
                    "nome": "Llamar de otra seccion",
                    "sexo": "-",
                }
            )
            continue

        if escolha < 1 or escolha > len(opcoes):
            print("Opcao invalida.")
            return []

        operador_escolhido = opcoes[escolha - 1]
        ids_escolhidos.add(int(operador_escolhido["id"]))
        escolhidos.append(
            {
                "externo": False,
                "funcionario": operador_escolhido,
                "nome": operador_escolhido["nome"],
                "sexo": operador_escolhido["sexo"],
            }
        )

    return escolhidos


def remover_funcionarios_por_id(
    funcionarios: List[Funcionario],
    ids_remover: set[int],
) -> List[Funcionario]:
    return [
        funcionario
        for funcionario in funcionarios
        if int(funcionario["id"]) not in ids_remover
    ]


def salvar_alocacao(
    alocacao: Dict[int, List[Funcionario]],
    tarefas: Dict[int, str],
    empilhadeiras: List[Dict[str, object]],
    data_producao: date,
) -> None:
    wb = abrir_planilha()
    ws_funcionarios = wb[ABA_FUNCIONARIOS]
    ws_alocacoes = wb[ABA_ALOCACOES]
    agora = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    data_texto = data_producao.strftime("%Y-%m-%d")

    garantir_colunas_alocacoes(ws_alocacoes)

    for linha, funcionarios in alocacao.items():
        for funcionario in funcionarios:
            linha_excel = int(funcionario["linha_excel"])
            ws_funcionarios.cell(row=linha_excel, column=6).value = linha
            funcionario_id = int(funcionario["id"])
            ws_alocacoes.append(
                [
                    agora,
                    data_texto,
                    linha,
                    funcionario_id,
                    funcionario["nome"],
                    funcionario["sexo"],
                    tarefas[funcionario_id],
                ]
            )

    for empilhadeira in empilhadeiras:
        funcionario = empilhadeira.get("funcionario")
        funcionario_id = int(funcionario["id"]) if funcionario else ""
        nome = funcionario["nome"] if funcionario else empilhadeira["nome"]
        sexo = funcionario["sexo"] if funcionario else empilhadeira["sexo"]
        ws_alocacoes.append(
            [
                agora,
                data_texto,
                "Empilhadeira",
                funcionario_id,
                nome,
                sexo,
                "Empilhadeira",
            ]
        )

    wb.save(ARQUIVO_EXCEL)


def contar_repeticoes_de_linha(alocacao: Dict[int, List[Funcionario]]) -> int:
    total = 0

    for linha, funcionarios in alocacao.items():
        for funcionario in funcionarios:
            if int(funcionario["ultima_linha"]) == linha:
                total += 1

    return total


def criar_docx_alocacao(
    alocacao: Dict[int, List[Funcionario]],
    tarefas: Dict[int, str],
    empilhadeiras: List[Dict[str, object]],
    data_producao: date,
) -> Optional[Path]:
    try:
        from docx import Document
        from docx.enum.text import WD_ALIGN_PARAGRAPH
        from docx.shared import Pt
    except ModuleNotFoundError:
        print("\nArquivo DOCX nao gerado.")
        print("Instale a dependencia com: pip install python-docx")
        return None

    PASTA_DOCX.mkdir(exist_ok=True)
    agora = datetime.now()
    caminho_docx = PASTA_DOCX / f"linhas_producao_{data_producao.strftime('%Y%m%d')}.docx"

    doc = Document()
    section = doc.sections[0]
    section.top_margin = Pt(54)
    section.bottom_margin = Pt(54)
    section.left_margin = Pt(54)
    section.right_margin = Pt(54)

    titulo = doc.add_heading("Lineas de Produccion", level=1)
    titulo.alignment = WD_ALIGN_PARAGRAPH.CENTER

    subtitulo = doc.add_paragraph(f"Fecha de produccion: {data_producao.strftime('%d/%m/%Y')}")
    subtitulo.alignment = WD_ALIGN_PARAGRAPH.CENTER

    doc.add_paragraph("")

    if empilhadeiras:
        doc.add_heading("Carretilla", level=2)
        tabela_empilhadeira = doc.add_table(rows=1, cols=3)
        tabela_empilhadeira.style = "Table Grid"
        cabecalho_empilhadeira = tabela_empilhadeira.rows[0].cells
        cabecalho_empilhadeira[0].text = "N."
        cabecalho_empilhadeira[1].text = "Empleado"
        cabecalho_empilhadeira[2].text = "Tarea"

        for indice, empilhadeira in enumerate(empilhadeiras, start=1):
            celulas = tabela_empilhadeira.add_row().cells
            celulas[0].text = str(indice)
            celulas[1].text = str(empilhadeira["nome"])
            celulas[2].text = "Carretilla"

        doc.add_paragraph("")

    for linha in range(1, TOTAL_LINHAS + 1):
        doc.add_heading(f"Linea {linha}", level=2)

        tabela = doc.add_table(rows=1, cols=3)
        tabela.style = "Table Grid"
        cabecalho = tabela.rows[0].cells
        cabecalho[0].text = "N."
        cabecalho[1].text = "Empleado"
        cabecalho[2].text = "Tarea"

        proximo_indice = 1
        funcionario_chamar_outra_sessao_id = None
        if linha in LINHAS_COM_MINIMO_HOMENS:
            tem_echar = any(
                tarefas[int(funcionario["id"])] == "Echar"
                for funcionario in alocacao[linha]
            )
            if not tem_echar:
                funcionaria_chamar_outra_sessao = next(
                    (
                        funcionario
                        for funcionario in alocacao[linha]
                        if funcionario["sexo"] == "F"
                    ),
                    None,
                )
                nome_chamar_outra_sessao = "Llamar de otra seccion"
                if funcionaria_chamar_outra_sessao is not None:
                    funcionario_chamar_outra_sessao_id = int(funcionaria_chamar_outra_sessao["id"])
                    nome_chamar_outra_sessao = (
                        f'{funcionaria_chamar_outra_sessao["nome"]} '
                        "(Llamar de otra seccion)"
                    )

                celulas = tabela.add_row().cells
                celulas[0].text = str(proximo_indice)
                celulas[1].text = nome_chamar_outra_sessao
                celulas[2].text = "Echar"
                proximo_indice += 1

        for funcionario in alocacao[linha]:
            if int(funcionario["id"]) == funcionario_chamar_outra_sessao_id:
                continue

            celulas = tabela.add_row().cells
            funcionario_id = int(funcionario["id"])
            tarefa = tarefas[funcionario_id]
            nome = str(funcionario["nome"])

            celulas[0].text = str(proximo_indice)
            celulas[1].text = nome
            celulas[2].text = tarefa
            proximo_indice += 1

        if not alocacao[linha]:
            celulas = tabela.add_row().cells
            celulas[0].text = "-"
            celulas[1].text = "Sin empleados"
            celulas[2].text = "-"

        doc.add_paragraph("")

    doc.save(caminho_docx)
    return caminho_docx


def gerar_linhas_de_producao() -> None:
    funcionarios = carregar_funcionarios()

    if not funcionarios:
        print("Cadastre funcionarios antes de gerar as linhas.")
        return

    data_producao = ler_data_producao()
    if data_producao is None:
        return

    semana = calcular_semana_rotacao(data_producao)
    dia = obter_dia_semana(data_producao)
    funcionarios_disponiveis = filtrar_funcionarios_disponiveis(funcionarios, semana, dia)
    total_folga = len(funcionarios) - len(funcionarios_disponiveis)

    print(
        f"Data da producao: {data_producao.strftime('%d/%m/%Y')} | "
        f"Dia: {dia} | Semana da rotacao: {semana}"
    )
    print(
        f"Funcionarios cadastrados: {len(funcionarios)} | "
        f"Em folga: {total_folga} | Disponiveis pela escala de folga: {len(funcionarios_disponiveis)}"
    )

    if not funcionarios_disponiveis:
        print("Nenhum funcionario disponivel nesse dia pela regra de folga.")
        return

    historico = carregar_historico_30_dias(data_producao)
    operadores_disponiveis = [
        funcionario
        for funcionario in funcionarios_disponiveis
        if funcionario["operador_empilhadeira"]
    ]

    print(
        "Operadores de empilhadeira disponiveis pela escala: "
        f"{len(operadores_disponiveis)}"
    )

    quantidade_empilhadeiras = ler_quantidade_empilhadeiras(len(operadores_disponiveis))
    if quantidade_empilhadeiras is None:
        return

    empilhadeiras = escolher_empilhadeiras_interativo(
        operadores_disponiveis,
        quantidade_empilhadeiras,
        historico,
    )
    if len(empilhadeiras) != quantidade_empilhadeiras:
        return

    ids_empilhadeira = {
        int(empilhadeira["funcionario"]["id"])
        for empilhadeira in empilhadeiras
        if not empilhadeira["externo"]
    }
    funcionarios_producao = remover_funcionarios_por_id(funcionarios_disponiveis, ids_empilhadeira)
    operadores_na_producao = [
        funcionario
        for funcionario in funcionarios_producao
        if funcionario["operador_empilhadeira"]
    ]

    total_disponivel = len(funcionarios_producao)
    print(f"Total que sera distribuido nas linhas: {total_disponivel}")
    if operadores_na_producao:
        print(
            "Operadores de empilhadeira nao usados que entrarao na producao: "
            f"{len(operadores_na_producao)}"
        )

    quantidades = ler_quantidades_por_linha(total_disponivel)
    if quantidades is None:
        return

    if not validar_capacidade(funcionarios_producao, quantidades, total_disponivel):
        return

    alocacao = gerar_alocacao(funcionarios_producao, quantidades, historico)
    if alocacao is None:
        print("Nao foi possivel gerar uma escala sem repetir a ultima linha trabalhada.")
        print("Cadastre mais funcionarios ou altere as quantidades por linha.")
        return

    tarefas = gerar_tarefas_alocacao(alocacao, historico)
    salvar_alocacao(alocacao, tarefas, empilhadeiras, data_producao)
    caminho_docx = criar_docx_alocacao(alocacao, tarefas, empilhadeiras, data_producao)
    total_repeticoes = contar_repeticoes_de_linha(alocacao)

    print("\nLinhas de producao geradas:")
    if empilhadeiras:
        print("\nEmpilhadeira:")
        for empilhadeira in empilhadeiras:
            print(f'  - {empilhadeira["nome"]} ({empilhadeira["sexo"]}) - Empilhadeira')

    for linha in range(1, TOTAL_LINHAS + 1):
        print(f"\nLinha {linha}:")
        if not alocacao[linha]:
            print("  Sem funcionarios.")
            continue

        for funcionario in alocacao[linha]:
            funcionario_id = int(funcionario["id"])
            print(f'  - {funcionario["nome"]} ({funcionario["sexo"]}) - {tarefas[funcionario_id]}')

    print(f"\nPlanilha atualizada: {ARQUIVO_EXCEL.resolve()}")
    print(f"Funcionarios que repetiram a ultima linha: {total_repeticoes}")
    if caminho_docx is not None:
        print(f"Arquivo para impressao criado: {caminho_docx.resolve()}")


def mostrar_menu() -> None:
    print("\n=== Controle de Linhas de Producao ===")
    print("1 - Cadastrar funcionario")
    print("2 - Gerar linhas de producao")
    print("3 - Listar funcionarios")
    print("4 - Remover funcionario")
    print("5 - Sair")


def main() -> None:
    criar_planilha_se_necessario()

    while True:
        mostrar_menu()
        opcao = input("Escolha uma opcao: ").strip()

        if opcao == "1":
            cadastrar_funcionario()
        elif opcao == "2":
            gerar_linhas_de_producao()
        elif opcao == "3":
            listar_funcionarios()
        elif opcao == "4":
            remover_funcionario()
        elif opcao == "5":
            print("Encerrando.")
            break
        else:
            print("Opcao invalida.")


if __name__ == "__main__":
    main()
