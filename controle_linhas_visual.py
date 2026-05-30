from __future__ import annotations

import os
import calendar
from datetime import date, datetime
from pathlib import Path
from tkinter import messagebox

import customtkinter as ctk

import controle_linhas_producao as core


ctk.set_appearance_mode("light")
ctk.set_default_color_theme("blue")


class ControleLinhasApp(ctk.CTk):
    def __init__(self) -> None:
        super().__init__()

        self.title(f"{core.APP_NAME} v{core.APP_VERSION}")
        self.geometry("1120x720")
        self.minsize(1040, 660)

        self.funcionarios = []
        self.funcionarios_disponiveis = []
        self.operadores_disponiveis = []
        self.ultima_alocacao = None
        self.ultimas_tarefas = None
        self.ultimo_docx: Path | None = None
        self.resumo_base = "Informe a data e calcule os disponiveis."
        self.total_disponivel_linhas = 0
        self.mes_calendario = date.today().replace(day=1)
        self.dia_calendario_selecionado = date.today()

        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(1, weight=1)

        self._criar_header()
        self._criar_abas()
        self._criar_footer()
        self.carregar_dados()

    def _criar_header(self) -> None:
        header = ctk.CTkFrame(self, corner_radius=0, fg_color="#12324a")
        header.grid(row=0, column=0, sticky="ew")
        header.grid_columnconfigure(0, weight=1)

        titulo = ctk.CTkLabel(
            header,
            text=f"{core.APP_NAME} v{core.APP_VERSION}",
            text_color="white",
            font=ctk.CTkFont(size=24, weight="bold"),
        )
        titulo.grid(row=0, column=0, padx=24, pady=(18, 2), sticky="w")

        subtitulo = ctk.CTkLabel(
            header,
            text="Turnos con descansos, carretilla elevadora, tareas y DOCX para imprimir",
            text_color="#d7e5ee",
            font=ctk.CTkFont(size=13),
        )
        subtitulo.grid(row=1, column=0, padx=24, pady=(0, 18), sticky="w")

    def _criar_footer(self) -> None:
        footer = ctk.CTkFrame(self, corner_radius=0, fg_color="#eef2f5")
        footer.grid(row=2, column=0, sticky="ew")
        footer.grid_columnconfigure(0, weight=1)

        assinatura = ctk.CTkLabel(
            footer,
            text=(
                f"Version {core.APP_VERSION} | Build {core.APP_BUILD} | "
                f"Desarrollado por {core.APP_AUTHOR} | {core.APP_REPOSITORY}"
            ),
            text_color="#435363",
            font=ctk.CTkFont(size=12),
        )
        assinatura.grid(row=0, column=0, padx=18, pady=7, sticky="e")

    def _criar_abas(self) -> None:
        self.tabs = ctk.CTkTabview(self)
        self.tabs.grid(row=1, column=0, padx=18, pady=18, sticky="nsew")

        self.tab_funcionarios = self.tabs.add("Empleados")
        self.tab_calendario = self.tabs.add("Calendario")
        self.tab_gerar = self.tabs.add("Generar turno")
        self.tab_resultado = self.tabs.add("Resultado")

        self._criar_tab_funcionarios()
        self._criar_tab_calendario()
        self._criar_tab_gerar()
        self._criar_tab_resultado()

    def _criar_tab_funcionarios(self) -> None:
        tab = self.tab_funcionarios
        tab.grid_columnconfigure(0, weight=1)
        tab.grid_rowconfigure(1, weight=1)

        acoes = ctk.CTkFrame(tab)
        acoes.grid(row=0, column=0, padx=12, pady=12, sticky="ew")
        for coluna in range(8):
            acoes.grid_columnconfigure(coluna, weight=1)

        ctk.CTkButton(acoes, text="Anadir empleado", command=self.abrir_janela_adicionar).grid(
            row=0, column=0, rowspan=2, padx=8, pady=10, sticky="ew"
        )

        self.resumo_funcionarios_label = ctk.CTkLabel(
            acoes,
            text="Disponibles hoy: 0 | De descanso: 0 | Operadores disponibles: 0",
            fg_color="#12324a",
            text_color="white",
            corner_radius=8,
            font=ctk.CTkFont(size=14, weight="bold"),
            padx=10,
            pady=8,
        )
        self.resumo_funcionarios_label.grid(row=0, column=1, columnspan=3, rowspan=2, padx=8, pady=10, sticky="ew")

        ctk.CTkLabel(acoes, text="Estado").grid(row=0, column=4, padx=8, pady=(8, 0), sticky="w")

        self.filtro_status_combo = ctk.CTkComboBox(
            acoes,
            values=["Todos", "Disponibles", "Descanso"],
            state="readonly",
            command=lambda _valor: self.atualizar_tabela_funcionarios(),
        )
        self.filtro_status_combo.set("Todos")
        self.filtro_status_combo.grid(row=1, column=4, padx=8, pady=(0, 10), sticky="ew")

        ctk.CTkLabel(acoes, text="Grupo de descanso").grid(row=0, column=5, padx=8, pady=(8, 0), sticky="w")

        self.filtro_grupo_combo = ctk.CTkComboBox(
            acoes,
            values=["Todos grupos", "Grupo 1", "Grupo 2", "Grupo 3", "Grupo 4"],
            state="readonly",
            command=lambda _valor: self.atualizar_tabela_funcionarios(),
        )
        self.filtro_grupo_combo.set("Todos grupos")
        self.filtro_grupo_combo.grid(row=1, column=5, padx=8, pady=(0, 10), sticky="ew")

        ctk.CTkLabel(acoes, text="Sexo").grid(row=0, column=6, padx=8, pady=(8, 0), sticky="w")

        self.filtro_sexo_combo = ctk.CTkComboBox(
            acoes,
            values=["Todos sexos", "M", "F"],
            state="readonly",
            command=lambda _valor: self.atualizar_tabela_funcionarios(),
        )
        self.filtro_sexo_combo.set("Todos sexos")
        self.filtro_sexo_combo.grid(row=1, column=6, padx=8, pady=(0, 10), sticky="ew")

        ctk.CTkLabel(acoes, text="Operador carretilla").grid(row=0, column=7, padx=8, pady=(8, 0), sticky="w")

        self.filtro_empilhadeira_check = ctk.CTkCheckBox(
            acoes,
            text="Solo operadores",
            command=self.atualizar_tabela_funcionarios,
        )
        self.filtro_empilhadeira_check.grid(row=1, column=7, padx=8, pady=(0, 10), sticky="w")

        self.lista_funcionarios_frame = ctk.CTkScrollableFrame(tab)
        self.lista_funcionarios_frame.grid(row=1, column=0, padx=12, pady=(0, 12), sticky="nsew")
        self.lista_funcionarios_frame.grid_columnconfigure(2, weight=1)

    def _criar_tab_calendario(self) -> None:
        tab = self.tab_calendario
        tab.grid_columnconfigure(0, weight=3)
        tab.grid_columnconfigure(1, weight=2)
        tab.grid_rowconfigure(0, weight=1)

        painel_calendario = ctk.CTkFrame(tab)
        painel_calendario.grid(row=0, column=0, padx=12, pady=12, sticky="nsew")
        painel_calendario.grid_columnconfigure(0, weight=1)
        painel_calendario.grid_rowconfigure(1, weight=1)

        topo = ctk.CTkFrame(painel_calendario, fg_color="transparent")
        topo.grid(row=0, column=0, padx=12, pady=(12, 6), sticky="ew")
        topo.grid_columnconfigure(1, weight=1)

        ctk.CTkButton(topo, text="<", width=44, command=lambda: self.mudar_mes_calendario(-1)).grid(
            row=0, column=0, padx=(0, 8), sticky="w"
        )
        self.mes_calendario_label = ctk.CTkLabel(
            topo,
            text="",
            font=ctk.CTkFont(size=20, weight="bold"),
        )
        self.mes_calendario_label.grid(row=0, column=1, padx=8, sticky="ew")
        ctk.CTkButton(topo, text=">", width=44, command=lambda: self.mudar_mes_calendario(1)).grid(
            row=0, column=2, padx=(8, 0), sticky="e"
        )

        self.calendario_frame = ctk.CTkFrame(painel_calendario, fg_color="transparent")
        self.calendario_frame.grid(row=1, column=0, padx=12, pady=8, sticky="nsew")
        for coluna in range(7):
            self.calendario_frame.grid_columnconfigure(coluna, weight=1, uniform="cal")
        for linha in range(7):
            self.calendario_frame.grid_rowconfigure(linha, weight=1, uniform="cal")

        painel_lista = ctk.CTkFrame(tab)
        painel_lista.grid(row=0, column=1, padx=12, pady=12, sticky="nsew")
        painel_lista.grid_columnconfigure(0, weight=1)
        painel_lista.grid_rowconfigure(3, weight=1)

        ctk.CTkLabel(
            painel_lista,
            text="Legenda",
            font=ctk.CTkFont(size=18, weight="bold"),
        ).grid(row=0, column=0, padx=14, pady=(14, 8), sticky="w")

        self.legenda_frame = ctk.CTkFrame(painel_lista, fg_color="transparent")
        self.legenda_frame.grid(row=1, column=0, padx=14, pady=(0, 12), sticky="ew")
        self._criar_legenda_calendario()

        self.dia_selecionado_label = ctk.CTkLabel(
            painel_lista,
            text="Seleccione un dia",
            fg_color="#12324a",
            text_color="white",
            corner_radius=8,
            font=ctk.CTkFont(size=15, weight="bold"),
            padx=10,
            pady=8,
        )
        self.dia_selecionado_label.grid(row=2, column=0, padx=14, pady=(4, 10), sticky="ew")

        self.lista_folga_frame = ctk.CTkScrollableFrame(painel_lista)
        self.lista_folga_frame.grid(row=3, column=0, padx=14, pady=(0, 14), sticky="nsew")
        self.lista_folga_frame.grid_columnconfigure(0, weight=1)

    def _criar_tab_gerar(self) -> None:
        tab = self.tab_gerar
        tab.grid_columnconfigure(0, weight=1)
        tab.grid_columnconfigure(1, weight=1)

        painel = ctk.CTkFrame(tab)
        painel.grid(row=0, column=0, padx=12, pady=12, sticky="nsew")
        painel.grid_columnconfigure(1, weight=1)

        self.data_frame = ctk.CTkFrame(painel, fg_color="transparent")
        self.data_frame.grid(row=0, column=0, columnspan=2, sticky="ew")
        self.data_frame.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(self.data_frame, text="Fecha de produccion").grid(row=0, column=0, padx=10, pady=10, sticky="w")
        self.data_entry = ctk.CTkEntry(self.data_frame)
        self.data_entry.insert(0, date.today().strftime("%d/%m/%Y"))
        self.data_entry.grid(row=0, column=1, padx=10, pady=10, sticky="ew")

        ctk.CTkButton(self.data_frame, text="Calcular disponibles", command=self.calcular_disponiveis).grid(
            row=1, column=0, columnspan=2, padx=10, pady=8, sticky="ew"
        )

        self.resumo_label = ctk.CTkLabel(painel, text="Indique la fecha y calcule los disponibles.", justify="left")
        self.resumo_label.grid(row=2, column=0, columnspan=2, padx=10, pady=8, sticky="w")

        self.linhas_frame = ctk.CTkFrame(painel, fg_color="transparent")
        self.linhas_frame.grid(row=3, column=0, columnspan=2, sticky="ew")
        self.linhas_frame.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(self.linhas_frame, text="Personas por linea").grid(row=0, column=0, padx=10, pady=(16, 4), sticky="w")
        self.disponivel_linhas_label = ctk.CTkLabel(
            self.linhas_frame,
            text="Disponibles para lineas: 0",
            fg_color="#12324a",
            text_color="white",
            corner_radius=8,
            font=ctk.CTkFont(size=16, weight="bold"),
            padx=12,
            pady=8,
        )
        self.disponivel_linhas_label.grid(row=0, column=1, padx=10, pady=(12, 8), sticky="ew")
        self.linha_entries = {}
        for linha in range(1, core.TOTAL_LINHAS + 1):
            ctk.CTkLabel(self.linhas_frame, text=f"Linea {linha}").grid(row=linha, column=0, padx=10, pady=6, sticky="w")
            entry = ctk.CTkEntry(self.linhas_frame)
            entry.insert(0, "2" if linha <= 3 else "0")
            entry.grid(row=linha, column=1, padx=10, pady=6, sticky="ew")
            entry.bind("<KeyRelease>", lambda _event: self.atualizar_disponivel_linhas())
            self.linha_entries[linha] = entry

        self.gerar_button = ctk.CTkButton(self.linhas_frame, text="Generar turno", height=40, command=self.gerar_escala)
        self.gerar_button.grid(
            row=7, column=0, columnspan=2, padx=10, pady=18, sticky="ew"
        )

        self.painel_emp = ctk.CTkFrame(tab)
        self.painel_emp.grid(row=0, column=1, padx=12, pady=12, sticky="nsew")
        self.painel_emp.grid_columnconfigure(0, weight=1)

        ctk.CTkLabel(
            self.painel_emp,
            text="Carretillas elevadoras",
            font=ctk.CTkFont(size=18, weight="bold"),
        ).grid(row=0, column=0, padx=12, pady=(14, 6), sticky="w")

        self.qtd_emp_entry = ctk.CTkEntry(self.painel_emp, placeholder_text="Cantidad de carretillas")
        self.qtd_emp_entry.insert(0, "0")
        self.qtd_emp_entry.grid(row=1, column=0, padx=12, pady=8, sticky="ew")
        self.qtd_emp_entry.bind("<KeyRelease>", lambda _event: self.montar_selecao_empilhadeira(mostrar_erros=False))

        self.confirmar_emp_button = ctk.CTkButton(self.painel_emp, text="Confirmar carretillas", command=self.confirmar_empilhadeiras)
        self.confirmar_emp_button.grid(
            row=2, column=0, padx=12, pady=8, sticky="ew"
        )

        self.empilhadeira_frame = ctk.CTkScrollableFrame(self.painel_emp, height=390)
        self.empilhadeira_frame.grid(row=3, column=0, padx=12, pady=12, sticky="nsew")
        self.empilhadeira_frame.grid_columnconfigure(1, weight=1)
        self.empilhadeira_combos = []
        self.empilhadeiras_confirmadas = False
        self._mostrar_etapa_data()

    def _criar_tab_resultado(self) -> None:
        tab = self.tab_resultado
        tab.grid_columnconfigure(0, weight=1)
        tab.grid_rowconfigure(0, weight=1)

        self.resultado_text = ctk.CTkTextbox(tab, font=ctk.CTkFont(size=14), wrap="word")
        self.resultado_text.grid(row=0, column=0, padx=12, pady=12, sticky="nsew")

        botoes = ctk.CTkFrame(tab)
        botoes.grid(row=1, column=0, padx=12, pady=(0, 12), sticky="ew")
        botoes.grid_columnconfigure((0, 1), weight=1)

        ctk.CTkButton(botoes, text="Abrir DOCX", command=self.abrir_docx).grid(row=0, column=0, padx=8, pady=10, sticky="ew")
        ctk.CTkButton(botoes, text="Abrir carpeta", command=self.abrir_pasta_docx).grid(row=0, column=1, padx=8, pady=10, sticky="ew")

    def carregar_dados(self) -> None:
        self.funcionarios = core.carregar_funcionarios()
        self.atualizar_tabela_funcionarios()
        self.atualizar_calendario()

    def atualizar_tabela_funcionarios(self) -> None:
        for widget in self.lista_funcionarios_frame.winfo_children():
            widget.destroy()

        hoje = date.today()
        semana = core.calcular_semana_rotacao(hoje)
        dia = core.obter_dia_semana(hoje)
        disponiveis = [
            funcionario
            for funcionario in self.funcionarios
            if not core.funcionario_esta_de_folga(funcionario, semana, dia)
        ]
        operadores_disponiveis = [
            funcionario
            for funcionario in disponiveis
            if funcionario["operador_empilhadeira"]
        ]
        self.resumo_funcionarios_label.configure(
            text=(
                f"Disponibles hoy: {len(disponiveis)} | "
                f"De descanso: {len(self.funcionarios) - len(disponiveis)} | "
                f"Operadores disponibles: {len(operadores_disponiveis)}"
            )
        )

        ids_disponiveis = {int(funcionario["id"]) for funcionario in disponiveis}
        status_filtro = self.filtro_status_combo.get()
        sexo_filtro = self.filtro_sexo_combo.get()
        grupo_filtro = self.filtro_grupo_combo.get()
        somente_operadores = bool(self.filtro_empilhadeira_check.get())

        funcionarios_filtrados = sorted(
            self.funcionarios,
            key=lambda funcionario: str(funcionario["nome"]).lower(),
        )

        self._criar_cabecalho_lista_funcionarios()
        linha_visual = 1

        for funcionario in funcionarios_filtrados:
            esta_disponivel = int(funcionario["id"]) in ids_disponiveis

            if status_filtro == "Disponibles" and not esta_disponivel:
                continue
            if status_filtro == "Descanso" and esta_disponivel:
                continue
            if sexo_filtro in {"M", "F"} and funcionario["sexo"] != sexo_filtro:
                continue
            if grupo_filtro.startswith("Grupo ") and int(funcionario["grupo_folga"]) != int(grupo_filtro[-1]):
                continue
            if somente_operadores and not funcionario["operador_empilhadeira"]:
                continue

            self._criar_linha_funcionario(linha_visual, funcionario, esta_disponivel)
            linha_visual += 1

    def _criar_cabecalho_lista_funcionarios(self) -> None:
        labels = ["", "Nombre", "Sexo", "Grupo", "Carretilla", "Estado"]
        for coluna, texto in enumerate(labels):
            ctk.CTkLabel(
                self.lista_funcionarios_frame,
                text=texto,
                font=ctk.CTkFont(size=13, weight="bold"),
            ).grid(row=0, column=coluna, padx=6, pady=(4, 8), sticky="ew")

    def _criar_linha_funcionario(self, linha: int, funcionario, esta_disponivel: bool) -> None:
        cor = "#dff3e5" if esta_disponivel else "#f7d7d7"
        status = "Disponible" if esta_disponivel else "Descanso"

        ctk.CTkButton(
            self.lista_funcionarios_frame,
            text="Editar",
            width=58,
            height=32,
            command=lambda funcionario=funcionario: self.abrir_janela_funcionario(funcionario),
        ).grid(row=linha, column=0, padx=4, pady=4, sticky="ew")

        valores = [
            str(funcionario["nome"]),
            str(funcionario["sexo"]),
            str(funcionario["grupo_folga"]),
            "Si" if funcionario["operador_empilhadeira"] else "No",
            status,
        ]

        for deslocamento, valor in enumerate(valores, start=1):
            ctk.CTkLabel(
                self.lista_funcionarios_frame,
                text=valor,
                fg_color=cor,
                corner_radius=6,
                padx=8,
                pady=8,
                anchor="w" if deslocamento == 2 else "center",
            ).grid(row=linha, column=deslocamento, padx=4, pady=4, sticky="ew")

    def abrir_janela_adicionar(self) -> None:
        self.abrir_janela_funcionario()

    def abrir_janela_funcionario(self, funcionario=None) -> None:
        janela = ctk.CTkToplevel(self)
        janela.title("Editar empleado" if funcionario else "Anadir empleado")
        janela.geometry("430x410")
        janela.transient(self)
        janela.grab_set()
        janela.grid_columnconfigure(1, weight=1)

        ctk.CTkLabel(janela, text="Nombre").grid(row=0, column=0, padx=18, pady=(24, 8), sticky="w")
        nome_entry = ctk.CTkEntry(janela)
        nome_entry.grid(row=0, column=1, padx=18, pady=(24, 8), sticky="ew")
        if funcionario:
            nome_entry.insert(0, str(funcionario["nome"]))

        ctk.CTkLabel(janela, text="Sexo").grid(row=1, column=0, padx=18, pady=8, sticky="w")
        sexo_combo = ctk.CTkComboBox(janela, values=["M", "F"], state="readonly")
        sexo_combo.set(str(funcionario["sexo"]) if funcionario else "F")
        sexo_combo.grid(row=1, column=1, padx=18, pady=8, sticky="ew")

        ctk.CTkLabel(janela, text="Grupo de descanso").grid(row=2, column=0, padx=18, pady=8, sticky="w")
        grupo_combo = ctk.CTkComboBox(janela, values=["1", "2", "3", "4"], state="readonly")
        grupo_combo.set(str(funcionario["grupo_folga"]) if funcionario else "1")
        grupo_combo.grid(row=2, column=1, padx=18, pady=8, sticky="ew")

        empilhadeira_check = ctk.CTkCheckBox(janela, text="Operador de carretilla")
        empilhadeira_check.grid(row=3, column=0, columnspan=2, padx=18, pady=12, sticky="w")
        if funcionario and funcionario["operador_empilhadeira"]:
            empilhadeira_check.select()

        def salvar() -> None:
            nome = nome_entry.get().strip()
            if not nome:
                messagebox.showerror("Empleado", "Indique el nombre del empleado.", parent=janela)
                return

            wb = core.abrir_planilha()
            ws = wb[core.ABA_FUNCIONARIOS]
            core.garantir_colunas_funcionarios(ws)

            valores = [
                nome,
                sexo_combo.get(),
                int(grupo_combo.get()),
                "S" if empilhadeira_check.get() else "N",
            ]

            if funcionario:
                linha_excel = int(funcionario["linha_excel"])
                ws.cell(row=linha_excel, column=2).value = valores[0]
                ws.cell(row=linha_excel, column=3).value = valores[1]
                ws.cell(row=linha_excel, column=4).value = valores[2]
                ws.cell(row=linha_excel, column=5).value = valores[3]
            else:
                funcionario_id = core.proximo_id(ws)
                ws.append([funcionario_id, valores[0], valores[1], valores[2], valores[3], 0])

            wb.save(core.ARQUIVO_EXCEL)
            janela.destroy()
            self.carregar_dados()

        ctk.CTkButton(janela, text="Guardar", height=38, command=salvar).grid(
            row=4, column=0, columnspan=2, padx=18, pady=(24, 8), sticky="ew"
        )
        ctk.CTkButton(janela, text="Cancelar", fg_color="#777777", command=janela.destroy).grid(
            row=5, column=0, columnspan=2, padx=18, pady=8, sticky="ew"
        )

        if funcionario:
            ctk.CTkButton(
                janela,
                text="Eliminar empleado",
                fg_color="#b33636",
                hover_color="#8f2929",
                command=lambda: self.excluir_funcionario(funcionario, janela),
            ).grid(row=6, column=0, columnspan=2, padx=18, pady=(14, 8), sticky="ew")

    def _criar_legenda_calendario(self) -> None:
        itens = [
            ("#eef2f5", "Sin descansos"),
            ("#d6e9ff", "1 grupo de descanso"),
            ("#ffe4b8", "2 grupos de descanso"),
            ("#f2b4b4", "Todos los grupos"),
            ("#12324a", "Dia seleccionado"),
        ]
        for linha, (cor, texto) in enumerate(itens):
            ctk.CTkLabel(
                self.legenda_frame,
                text="",
                fg_color=cor,
                width=28,
                height=20,
                corner_radius=5,
            ).grid(row=linha, column=0, padx=(0, 8), pady=4, sticky="w")
            ctk.CTkLabel(self.legenda_frame, text=texto).grid(row=linha, column=1, padx=4, pady=4, sticky="w")

    def mudar_mes_calendario(self, deslocamento: int) -> None:
        ano = self.mes_calendario.year
        mes = self.mes_calendario.month + deslocamento
        while mes < 1:
            mes += 12
            ano -= 1
        while mes > 12:
            mes -= 12
            ano += 1
        self.mes_calendario = date(ano, mes, 1)
        self.atualizar_calendario()

    def obter_grupos_folga_data(self, data_ref: date) -> list[int]:
        semana = core.calcular_semana_rotacao(data_ref)
        dia = core.obter_dia_semana(data_ref)
        return [
            grupo
            for grupo in range(1, 5)
            if dia in core.FOLGAS_POR_SEMANA[semana][grupo]
        ]

    def obter_cor_calendario(self, data_ref: date) -> str:
        if data_ref == self.dia_calendario_selecionado:
            return "#12324a"

        total_grupos = len(self.obter_grupos_folga_data(data_ref))
        if total_grupos == 0:
            return "#eef2f5"
        if total_grupos == 1:
            return "#d6e9ff"
        if total_grupos == 2:
            return "#ffe4b8"
        return "#f2b4b4"

    def atualizar_calendario(self) -> None:
        for widget in self.calendario_frame.winfo_children():
            widget.destroy()

        meses = [
            "enero",
            "febrero",
            "marzo",
            "abril",
            "mayo",
            "junio",
            "julio",
            "agosto",
            "septiembre",
            "octubre",
            "noviembre",
            "diciembre",
        ]
        self.mes_calendario_label.configure(
            text=f"{meses[self.mes_calendario.month - 1].capitalize()} {self.mes_calendario.year}"
        )

        dias = ["Lun", "Mar", "Mie", "Jue", "Vie", "Sab", "Dom"]
        for coluna, texto in enumerate(dias):
            ctk.CTkLabel(
                self.calendario_frame,
                text=texto,
                font=ctk.CTkFont(size=13, weight="bold"),
            ).grid(row=0, column=coluna, padx=4, pady=4, sticky="nsew")

        primeiro_dia, total_dias = calendar.monthrange(self.mes_calendario.year, self.mes_calendario.month)
        linha = 1
        coluna = primeiro_dia
        for dia_numero in range(1, total_dias + 1):
            data_ref = date(self.mes_calendario.year, self.mes_calendario.month, dia_numero)
            grupos = self.obter_grupos_folga_data(data_ref)
            cor = self.obter_cor_calendario(data_ref)
            texto_cor = "white" if data_ref == self.dia_calendario_selecionado else "#1f2933"
            texto = f"{dia_numero}\nG: {', '.join(str(grupo) for grupo in grupos) if grupos else '-'}"

            ctk.CTkButton(
                self.calendario_frame,
                text=texto,
                fg_color=cor,
                hover_color="#8fb7d8",
                text_color=texto_cor,
                corner_radius=8,
                command=lambda data_ref=data_ref: self.selecionar_dia_calendario(data_ref),
            ).grid(row=linha, column=coluna, padx=4, pady=4, sticky="nsew")

            coluna += 1
            if coluna > 6:
                coluna = 0
                linha += 1

        self.atualizar_lista_folga_calendario()

    def selecionar_dia_calendario(self, data_ref: date) -> None:
        self.dia_calendario_selecionado = data_ref
        if self.mes_calendario.month != data_ref.month or self.mes_calendario.year != data_ref.year:
            self.mes_calendario = data_ref.replace(day=1)
        self.atualizar_calendario()

    def atualizar_lista_folga_calendario(self) -> None:
        for widget in self.lista_folga_frame.winfo_children():
            widget.destroy()

        data_ref = self.dia_calendario_selecionado
        semana = core.calcular_semana_rotacao(data_ref)
        dia_semana = core.obter_dia_semana(data_ref)
        grupos = self.obter_grupos_folga_data(data_ref)
        funcionarios_folga = sorted(
            [
                funcionario
                for funcionario in self.funcionarios
                if core.funcionario_esta_de_folga(funcionario, semana, dia_semana)
            ],
            key=lambda funcionario: str(funcionario["nome"]).lower(),
        )

        self.dia_selecionado_label.configure(
            text=(
                f"{data_ref.strftime('%d/%m/%Y')} | {dia_semana}\n"
                f"Grupos: {', '.join(str(grupo) for grupo in grupos) if grupos else '-'} | "
                f"De descanso: {len(funcionarios_folga)}"
            )
        )

        if not funcionarios_folga:
            ctk.CTkLabel(
                self.lista_folga_frame,
                text="Ningun empleado de descanso.",
            ).grid(row=0, column=0, padx=8, pady=8, sticky="w")
            return

        for linha, funcionario in enumerate(funcionarios_folga):
            texto = (
                f'{funcionario["nome"]} | '
                f'Sexo: {funcionario["sexo"]} | '
                f'Grupo {funcionario["grupo_folga"]}'
            )
            ctk.CTkLabel(
                self.lista_folga_frame,
                text=texto,
                fg_color="#f7d7d7",
                corner_radius=6,
                padx=8,
                pady=8,
                anchor="w",
            ).grid(row=linha, column=0, padx=4, pady=4, sticky="ew")

    def excluir_funcionario(self, funcionario, janela=None) -> None:
        if not messagebox.askyesno("Eliminar", f'Eliminar "{funcionario["nome"]}"?', parent=janela or self):
            return

        wb = core.abrir_planilha()
        ws = wb[core.ABA_FUNCIONARIOS]
        core.garantir_colunas_funcionarios(ws)
        ws.delete_rows(int(funcionario["linha_excel"]), 1)
        wb.save(core.ARQUIVO_EXCEL)
        if janela is not None:
            janela.destroy()
        self.carregar_dados()

    def obter_data_producao(self) -> date | None:
        try:
            return datetime.strptime(self.data_entry.get().strip(), "%d/%m/%Y").date()
        except ValueError:
            messagebox.showerror("Fecha", "Use el formato dd/mm/aaaa.")
            return None

    def _mostrar_etapa_data(self) -> None:
        self.resumo_base = "Indique la fecha y calcule los disponibles."
        self.resumo_label.configure(text=self.resumo_base)
        self.total_disponivel_linhas = 0
        self.painel_emp.grid_remove()
        self.linhas_frame.grid_remove()
        self.empilhadeiras_confirmadas = False

    def _mostrar_etapa_empilhadeira(self) -> None:
        self.painel_emp.grid()
        self.linhas_frame.grid_remove()
        self.empilhadeiras_confirmadas = False

    def _mostrar_etapa_linhas(self) -> None:
        self.painel_emp.grid()
        self.linhas_frame.grid()
        self.empilhadeiras_confirmadas = True

    def calcular_disponiveis(self) -> None:
        data_producao = self.obter_data_producao()
        if data_producao is None:
            return

        self.funcionarios = core.carregar_funcionarios()
        semana = core.calcular_semana_rotacao(data_producao)
        dia = core.obter_dia_semana(data_producao)
        self.funcionarios_disponiveis = core.filtrar_funcionarios_disponiveis(self.funcionarios, semana, dia)
        self.operadores_disponiveis = [
            funcionario for funcionario in self.funcionarios_disponiveis if funcionario["operador_empilhadeira"]
        ]

        texto = (
            f"Fecha: {data_producao.strftime('%d/%m/%Y')}\n"
            f"Dia: {dia} | Semana de rotacion: {semana}\n"
            f"Registrados: {len(self.funcionarios)}\n"
            f"De descanso: {len(self.funcionarios) - len(self.funcionarios_disponiveis)}\n"
            f"Disponibles para turno: {len(self.funcionarios_disponiveis)}\n"
            f"Operadores de carretilla disponibles: {len(self.operadores_disponiveis)}"
        )
        self.resumo_base = texto
        self.resumo_label.configure(text=texto)
        self.montar_selecao_empilhadeira()
        self._mostrar_etapa_empilhadeira()

    def montar_selecao_empilhadeira(self, mostrar_erros: bool = True) -> None:
        for widget in self.empilhadeira_frame.winfo_children():
            widget.destroy()
        self.empilhadeira_combos = []

        try:
            quantidade = int(self.qtd_emp_entry.get().strip() or "0")
        except ValueError:
            if mostrar_erros:
                messagebox.showerror("Carretilla", "Indique una cantidad valida.")
            return

        if quantidade < 0:
            if mostrar_erros:
                messagebox.showerror("Carretilla", "La cantidad no puede ser negativa.")
            return

        if not self.funcionarios_disponiveis:
            if mostrar_erros:
                messagebox.showwarning("Carretilla", "Calcule los disponibles primero.")
            return

        historico = {}
        data_producao = self.obter_data_producao()
        if data_producao is not None:
            historico = core.carregar_historico_30_dias(data_producao)

        operadores = core.ordenar_operadores_empilhadeira(self.operadores_disponiveis, historico)
        valores = ["Llamar de otra seccion"] + [f'{op["id"]} - {op["nome"]} ({op["sexo"]})' for op in operadores]

        for indice in range(quantidade):
            ctk.CTkLabel(self.empilhadeira_frame, text=f"Carretilla {indice + 1}").grid(
                row=indice, column=0, padx=8, pady=8, sticky="w"
            )
            combo = ctk.CTkComboBox(self.empilhadeira_frame, values=valores, state="readonly")
            combo.set(valores[0])
            combo.grid(row=indice, column=1, padx=8, pady=8, sticky="ew")
            self.empilhadeira_combos.append(combo)

    def confirmar_empilhadeiras(self) -> None:
        if not self.funcionarios_disponiveis:
            messagebox.showwarning("Carretilla", "Calcule los disponibles primero.")
            return

        try:
            quantidade = int(self.qtd_emp_entry.get().strip() or "0")
        except ValueError:
            messagebox.showerror("Carretilla", "Indique una cantidad valida.")
            return

        if len(self.empilhadeira_combos) != quantidade:
            self.montar_selecao_empilhadeira()

        empilhadeiras = self.montar_empilhadeiras()
        if empilhadeiras is None:
            return

        ids_empilhadeira = {
            int(item["funcionario"]["id"])
            for item in empilhadeiras
            if not item["externo"]
        }
        funcionarios_producao = core.remover_funcionarios_por_id(self.funcionarios_disponiveis, ids_empilhadeira)
        self.total_disponivel_linhas = len(funcionarios_producao)
        self.resumo_label.configure(
            text=(
                f"{self.resumo_base}\n"
                f"Carretillas confirmadas: {len(empilhadeiras)}\n"
                f"Disponibles para lineas: {len(funcionarios_producao)}"
            )
        )
        self._mostrar_etapa_linhas()
        self.atualizar_disponivel_linhas()

    def atualizar_disponivel_linhas(self) -> None:
        usado = 0
        entrada_invalida = False

        for entry in self.linha_entries.values():
            texto = entry.get().strip()
            if not texto:
                continue

            try:
                valor = int(texto)
            except ValueError:
                entrada_invalida = True
                continue

            usado += valor

        restante = self.total_disponivel_linhas - usado
        if entrada_invalida:
            texto = f"Disponibles para lineas: {self.total_disponivel_linhas} | Corrija valores invalidos"
            cor = "#a66a00"
            botao_estado = "disabled"
        elif restante < 0:
            texto = f"Disponibles para lineas: {self.total_disponivel_linhas} | Supera {-restante}"
            cor = "#b33636"
            botao_estado = "disabled"
        else:
            texto = f"Disponibles para lineas: {self.total_disponivel_linhas} | Quedan {restante}"
            cor = "#1f6f43" if restante == 0 else "#12324a"
            botao_estado = "normal"

        self.disponivel_linhas_label.configure(text=texto, fg_color=cor)
        self.gerar_button.configure(state=botao_estado)

    def ler_quantidades_linhas(self) -> dict[int, int] | None:
        quantidades = {}
        for linha, entry in self.linha_entries.items():
            try:
                quantidade = int(entry.get().strip())
            except ValueError:
                messagebox.showerror("Lineas", f"Cantidad invalida en la linea {linha}.")
                return None

            if quantidade < 0:
                messagebox.showerror("Lineas", f"La linea {linha} no puede tener cantidad negativa.")
                return None

            if linha in core.LINHAS_COM_MINIMO_HOMENS and quantidade < core.MINIMO_HOMENS:
                messagebox.showerror("Lineas", f"La linea {linha} necesita al menos {core.MINIMO_HOMENS} personas.")
                return None

            quantidades[linha] = quantidade

        return quantidades

    def montar_empilhadeiras(self) -> list[dict[str, object]] | None:
        selecionados = []
        ids_usados = set()

        operadores_por_id = {int(funcionario["id"]): funcionario for funcionario in self.operadores_disponiveis}
        for combo in self.empilhadeira_combos:
            valor = combo.get()
            if valor == "Llamar de otra seccion":
                selecionados.append({"externo": True, "nome": "Llamar de otra seccion", "sexo": "-"})
                continue

            funcionario_id = int(valor.split(" - ", 1)[0])
            if funcionario_id in ids_usados:
                messagebox.showerror("Carretilla", "El mismo operador fue seleccionado mas de una vez.")
                return None

            funcionario = operadores_por_id[funcionario_id]
            ids_usados.add(funcionario_id)
            selecionados.append(
                {
                    "externo": False,
                    "funcionario": funcionario,
                    "nome": funcionario["nome"],
                    "sexo": funcionario["sexo"],
                }
            )

        return selecionados

    def gerar_escala(self) -> None:
        data_producao = self.obter_data_producao()
        if data_producao is None:
            return

        if not self.empilhadeiras_confirmadas:
            messagebox.showwarning("Turno", "Confirme las carretillas antes de informar las lineas.")
            return

        if not self.funcionarios_disponiveis:
            messagebox.showerror("Turno", "No hay empleados disponibles en esa fecha.")
            return

        quantidades = self.ler_quantidades_linhas()
        if quantidades is None:
            return

        empilhadeiras = self.montar_empilhadeiras()
        if empilhadeiras is None:
            return

        ids_empilhadeira = {
            int(item["funcionario"]["id"])
            for item in empilhadeiras
            if not item["externo"]
        }
        funcionarios_producao = core.remover_funcionarios_por_id(self.funcionarios_disponiveis, ids_empilhadeira)

        total_linhas = sum(quantidades.values())
        if total_linhas > len(funcionarios_producao):
            messagebox.showerror(
                "Escala",
                f"Las lineas necesitan {total_linhas} personas, pero hay {len(funcionarios_producao)} disponibles.",
            )
            return

        historico = core.carregar_historico_30_dias(data_producao)
        alocacao = core.gerar_alocacao(funcionarios_producao, quantidades, historico)
        if alocacao is None:
            messagebox.showerror("Turno", "No fue posible montar el turno.")
            return

        tarefas = core.gerar_tarefas_alocacao(alocacao, historico)
        core.salvar_alocacao(alocacao, tarefas, empilhadeiras, data_producao)
        docx = core.criar_docx_alocacao(alocacao, tarefas, empilhadeiras, data_producao)

        self.ultima_alocacao = alocacao
        self.ultimas_tarefas = tarefas
        self.ultimo_docx = docx
        self.carregar_dados()
        self.mostrar_resultado(alocacao, tarefas, empilhadeiras, docx)
        self.tabs.set("Resultado")

    def mostrar_resultado(self, alocacao, tarefas, empilhadeiras, docx) -> None:
        self.resultado_text.delete("1.0", "end")

        if empilhadeiras:
            self.resultado_text.insert("end", "Carretilla:\n")
            for item in empilhadeiras:
                self.resultado_text.insert("end", f'  - {item["nome"]} ({item["sexo"]}) - Carretilla\n')
            self.resultado_text.insert("end", "\n")

        for linha in range(1, core.TOTAL_LINHAS + 1):
            self.resultado_text.insert("end", f"Linea {linha}:\n")
            for funcionario in alocacao[linha]:
                funcionario_id = int(funcionario["id"])
                self.resultado_text.insert(
                    "end",
                    f'  - {funcionario["nome"]} ({funcionario["sexo"]}) - {tarefas[funcionario_id]}\n',
                )
            self.resultado_text.insert("end", "\n")

        if docx is not None:
            self.resultado_text.insert("end", f"DOCX creado:\n{docx.resolve()}\n")

    def abrir_docx(self) -> None:
        if self.ultimo_docx is None or not self.ultimo_docx.exists():
            messagebox.showwarning("DOCX", "No se ha generado ningun DOCX en esta sesion.")
            return
        os.startfile(self.ultimo_docx.resolve())

    def abrir_pasta_docx(self) -> None:
        core.PASTA_DOCX.mkdir(exist_ok=True)
        os.startfile(core.PASTA_DOCX.resolve())


if __name__ == "__main__":
    app = ControleLinhasApp()
    app.mainloop()
