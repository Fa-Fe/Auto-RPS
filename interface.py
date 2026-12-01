import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from pathlib import Path
import calendar
from datetime import date
import re

from autorps import (
    MESES,
    interpretar_data,
    extrair_info_nome_arquivo,
    processar_periodo,
    ler_celulas_planilha,
    detectar_sugestoes_por_aba,
    obter_contexto_linha,
    indice_para_coluna,
    indices_para_coordenada,
    formatar_moeda_brl,
)

_RE_DIGITOS = re.compile(r"\D")
_TECLAS_NAVEGACAO = {"BackSpace", "Delete", "Left", "Right", "Tab", "Return", "Escape"}


def _centralizar_janela(janela, largura, altura):
    x = (janela.winfo_screenwidth() // 2) - (largura // 2)
    y = (janela.winfo_screenheight() // 2) - (altura // 2)
    janela.geometry(f"{largura}x{altura}+{x}+{y}")


def formatar_digitacao_data(event, entry):
    ## Insere '/' automaticamente ao digitar números (DD/MM/AAAA) sem atrapalhar edição/backspace. ##
    if event.keysym in _TECLAS_NAVEGACAO or not event.char or not event.char.isdigit():
        return

    texto = entry.get()
    digitos = _RE_DIGITOS.sub("", texto)[:8]
    if len(digitos) <= 2:
        formatado = digitos
    elif len(digitos) <= 4:
        formatado = f"{digitos[:2]}/{digitos[2:]}"
    else:
        formatado = f"{digitos[:2]}/{digitos[2:4]}/{digitos[4:]}"

    if texto != formatado:
        entry.delete(0, tk.END)
        entry.insert(0, formatado)
        entry.icursor(tk.END)


def abrir_calendario_popup(janela_pai, entry_alvo):
    ## Abre um calendário leve em Tkinter puro para seleção de dia, mês e ano. ##
    try:
        data_atual = interpretar_data(entry_alvo.get())
    except Exception:
        data_atual = date.today()

    pop = tk.Toplevel(janela_pai)
    pop.title("Selecionar Data")
    pop.resizable(False, False)
    pop.transient(janela_pai)
    pop.grab_set()
    pop.geometry(f"290x275+{janela_pai.winfo_rootx() + 40}+{janela_pai.winfo_rooty() + 40}")

    nomes_meses = [nome for _, nome in MESES]
    mes_var = tk.StringVar(value=nomes_meses[data_atual.month - 1])
    ano_var = tk.IntVar(value=data_atual.year)
    dia_selecionado = data_atual.day
    cal = calendar.Calendar(firstweekday=0)

    frame_topo = ttk.Frame(pop, padding=(8, 8, 8, 4))
    frame_topo.pack(fill="x")

    def obter_mes_ano():
        try:
            idx_m = nomes_meses.index(mes_var.get()) + 1
        except ValueError:
            idx_m = data_atual.month
        try:
            a = int(ano_var.get())
        except Exception:
            a = data_atual.year
        return idx_m, a

    def mudar_mes(delta):
        m, a = obter_mes_ano()
        total = (a * 12 + (m - 1)) + delta
        mes_var.set(nomes_meses[total % 12])
        ano_var.set(total // 12)
        desenhar_dias()

    ttk.Button(frame_topo, text="◀", width=3, command=lambda: mudar_mes(-1)).pack(side="left")
    cb_mes = ttk.Combobox(frame_topo, textvariable=mes_var, values=nomes_meses, state="readonly", width=11)
    cb_mes.pack(side="left", padx=4)
    sp_ano = ttk.Spinbox(frame_topo, from_=1990, to=2100, textvariable=ano_var, width=6, command=lambda: desenhar_dias())
    sp_ano.pack(side="left", padx=(0, 4))
    ttk.Button(frame_topo, text="▶", width=3, command=lambda: mudar_mes(1)).pack(side="left")

    frame_grade = ttk.Frame(pop, padding=(8, 4, 8, 4))
    frame_grade.pack(expand=True, fill="both")

    def aplicar_data(dt):
        entry_alvo.delete(0, tk.END)
        entry_alvo.insert(0, dt.strftime("%d/%m/%Y"))
        pop.destroy()

    def desenhar_dias(*_):
        for widget in frame_grade.winfo_children():
            widget.destroy()

        for col, nome_dia in enumerate(("Seg", "Ter", "Qua", "Qui", "Sex", "Sáb", "Dom")):
            ttk.Label(frame_grade, text=nome_dia, anchor="center", font=("Segoe UI", 8, "bold")).grid(
                row=0, column=col, sticky="nsew", padx=1, pady=2
            )

        m, a = obter_mes_ano()
        for lin, semana in enumerate(cal.monthdayscalendar(a, m), start=1):
            for col, dia in enumerate(semana):
                if dia == 0:
                    ttk.Label(frame_grade, text="").grid(row=lin, column=col, padx=1, pady=1)
                else:
                    destaque = (dia == dia_selecionado and m == data_atual.month and a == data_atual.year)
                    tk.Button(
                        frame_grade,
                        text=str(dia),
                        width=3,
                        relief="solid" if destaque else "groove",
                        bg="#d0e8ff" if destaque else "#f5f5f5",
                        font=("Segoe UI", 8, "bold" if destaque else "normal"),
                        command=lambda d=dia: aplicar_data(date(a, m, d)),
                    ).grid(row=lin, column=col, sticky="nsew", padx=1, pady=1)

        for col in range(7):
            frame_grade.columnconfigure(col, weight=1)

    cb_mes.bind("<<ComboboxSelected>>", desenhar_dias)
    sp_ano.bind("<Return>", desenhar_dias)
    sp_ano.bind("<FocusOut>", desenhar_dias)

    frame_rodape = ttk.Frame(pop, padding=(8, 0, 8, 8))
    frame_rodape.pack(fill="x")
    ttk.Button(frame_rodape, text="Hoje", command=lambda: aplicar_data(date.today())).pack(side="left")
    ttk.Button(frame_rodape, text="Fechar", command=pop.destroy).pack(side="right")

    desenhar_dias()
    pop.wait_window()


def criar_janela_aguarde(root):
    ## Exibe aviso ao usuário para aguardar enquanto as planilhas e PDFs são processados. ##
    janela = tk.Toplevel(root)
    janela.title("Aguarde...")
    janela.resizable(False, False)
    janela.protocol("WM_DELETE_WINDOW", lambda: None)
    janela.attributes("-topmost", True)
    _centralizar_janela(janela, 420, 130)

    tk.Label(
        janela,
        text=(
            "O programa está em execução gerando as planilhas e PDFs.\n\n"
            "Por favor, tenha paciência e aguarde a conclusão..."
        ),
        padx=20,
        pady=25,
        justify="center",
        font=("Segoe UI", 10),
    ).pack(expand=True, fill="both")
    janela.update()
    return janela


def abrir_grade_visual_planilha(janela_pai, abas, selecoes_atuais):
    ## Permite clicar em até 1 célula de valor por aba em uma grade visual da planilha. ##
    selecoes_temp = dict(selecoes_atuais)
    confirmado = {"ok": False}

    pop = tk.Toplevel(janela_pai)
    pop.title("Selecione até 1 célula por Aba da Planilha")
    pop.geometry("860x580")
    pop.transient(janela_pai)
    pop.grab_set()

    frame_topo = ttk.Frame(pop, padding=(12, 10, 12, 4))
    frame_topo.pack(fill="x")
    ttk.Label(
        frame_topo,
        text=(
            "Navegue pelas abas abaixo e clique sobre a célula do Valor Total que deseja alterar em cada aba.\n"
            "Você pode selecionar 1 célula em uma, duas ou mais abas (as abas sem seleção não terão valores alterados)."
        ),
        font=("Segoe UI", 9, "bold"),
        justify="left",
    ).pack(side="left")

    notebook = ttk.Notebook(pop)
    notebook.pack(expand=True, fill="both", padx=12, pady=6)

    lbl_aba_atual = ttk.Label(pop, text="", font=("Segoe UI", 9, "bold"), padding=(12, 2))
    lbl_aba_atual.pack(fill="x")

    frame_resumo = ttk.LabelFrame(pop, text=" Células selecionadas por aba ", padding=(10, 6))
    frame_resumo.pack(fill="x", padx=12, pady=(2, 6))

    lbl_resumo_geral = ttk.Label(frame_resumo, text="", font=("Segoe UI", 9), justify="left")
    lbl_resumo_geral.pack(side="left", expand=True, fill="x")

    def obter_idx_aba_ativa():
        aba_id = notebook.select()
        return notebook.index(aba_id) if aba_id else 0

    def atualizar_titulos_e_resumo():
        for idx, aba in enumerate(abas):
            dados = selecoes_temp.get(idx)
            titulo = f" {aba['nome_aba']} [{dados['coord']}] " if (dados and dados.get("valor") is not None) else f" {aba['nome_aba']} "
            notebook.tab(idx, text=titulo)

        idx_ativa = obter_idx_aba_ativa()
        nome_aba_ativa = abas[idx_ativa]["nome_aba"]
        dados_ativa = selecoes_temp.get(idx_ativa)
        if dados_ativa and dados_ativa.get("valor") is not None:
            lbl_aba_atual.configure(
                text=(
                    f"✅ Aba '{nome_aba_ativa}': Célula {dados_ativa['coord']}  |  "
                    f"Linha: {dados_ativa['descricao']}  |  "
                    f"Valor: {formatar_moeda_brl(dados_ativa['valor'])}"
                ),
                foreground="#0b6623",
            )
        else:
            lbl_aba_atual.configure(
                text=f"ℹ️ Aba '{nome_aba_ativa}': Nenhuma célula selecionada nesta aba.",
                foreground="#555555",
            )

        if not selecoes_temp:
            lbl_resumo_geral.configure(
                text="Nenhuma aba possui célula selecionada ainda. Clique em pelo menos 1 célula com valor em R$.",
                foreground="#b35900",
            )
        else:
            partes = [
                f"• {selecoes_temp[i]['nome_aba']}: célula {selecoes_temp[i]['coord']} ({formatar_moeda_brl(selecoes_temp[i]['valor'])})"
                for i in sorted(selecoes_temp)
            ]
            lbl_resumo_geral.configure(text="\n".join(partes), foreground="#0b6623")

    def limpar_aba_atual():
        selecoes_temp.pop(obter_idx_aba_ativa(), None)
        atualizar_titulos_e_resumo()

    ttk.Button(frame_resumo, text="🗑️ Limpar seleção desta aba", command=limpar_aba_atual).pack(
        side="right", padx=(8, 0)
    )

    for idx_aba, aba in enumerate(abas):
        frame_aba = ttk.Frame(notebook, padding=4)
        notebook.add(frame_aba, text=f" {aba['nome_aba']} ")

        tree = ttk.Treeview(frame_aba, show="headings", selectmode="browse")
        scroll_y = ttk.Scrollbar(frame_aba, orient="vertical", command=tree.yview)
        scroll_x = ttk.Scrollbar(frame_aba, orient="horizontal", command=tree.xview)
        tree.configure(yscrollcommand=scroll_y.set, xscrollcommand=scroll_x.set)

        tree.grid(row=0, column=0, sticky="nsew")
        scroll_y.grid(row=0, column=1, sticky="ns")
        scroll_x.grid(row=1, column=0, sticky="ew")
        frame_aba.rowconfigure(0, weight=1)
        frame_aba.columnconfigure(0, weight=1)

        max_col = max(aba["max_coluna"], 6)
        colunas_ids = ["LINHA"] + [f"C{c}" for c in range(1, max_col + 1)]
        tree["columns"] = colunas_ids
        tree.heading("LINHA", text="#")
        tree.column("LINHA", width=45, anchor="center", stretch=False)

        for c in range(1, max_col + 1):
            col_id = f"C{c}"
            tree.heading(col_id, text=indice_para_coluna(c))
            tree.column(col_id, width=125, anchor="w", stretch=True)

        celulas_aba = aba["celulas"]
        linhas_com_dados = sorted({lin for lin, _ in celulas_aba})
        sel_aba = selecoes_temp.get(idx_aba)
        item_para_focar = None

        for lin in linhas_com_dados:
            valores_linha = [str(lin)] + [
                celulas_aba[(lin, c)]["texto"].replace("\n", " ") if (lin, c) in celulas_aba else ""
                for c in range(1, max_col + 1)
            ]
            iid = f"L{lin}"
            tree.insert("", "end", iid=iid, values=valores_linha)
            if sel_aba and sel_aba["linha"] == lin:
                item_para_focar = iid

        if item_para_focar:
            tree.selection_set(item_para_focar)
            tree.see(item_para_focar)
        elif linhas_com_dados:
            tree.see(f"L{linhas_com_dados[-1]}")

        def criar_handler_clique(tree_ref, idx_ref, aba_ref):
            def ao_clicar(event):
                item_id = tree_ref.identify_row(event.y)
                col_id = tree_ref.identify_column(event.x)
                if not item_id or not col_id or col_id == "#1":
                    return

                lin = int(item_id[1:])
                col = int(col_id[1:]) - 1
                info = aba_ref["celulas"].get((lin, col))
                coord = indices_para_coordenada(lin, col)

                if not info or info["valor"] is None or info["valor"] <= 0:
                    lbl_aba_atual.configure(
                        text=(
                            f"⚠️ Aba '{aba_ref['nome_aba']}': A célula {coord} "
                            f"('{info['texto'] if info else 'vazia'}') não contém um número positivo em R$."
                        ),
                        foreground="#b35900",
                    )
                    return

                selecoes_temp[idx_ref] = {
                    "idx_aba": idx_ref,
                    "nome_aba": aba_ref["nome_aba"],
                    "coord": coord,
                    "linha": lin,
                    "coluna": col,
                    "texto": info["texto"],
                    "valor": info["valor"],
                    "descricao": obter_contexto_linha(aba_ref, lin, col),
                }
                atualizar_titulos_e_resumo()

            return ao_clicar

        tree.bind("<ButtonRelease-1>", criar_handler_clique(tree, idx_aba, aba))

    notebook.bind("<<NotebookTabChanged>>", lambda _: atualizar_titulos_e_resumo())

    def confirmar_selecoes(*_):
        if not selecoes_temp:
            messagebox.showwarning(
                "Nenhuma célula selecionada",
                "Selecione pelo menos 1 célula com valor numérico em uma das abas antes de confirmar.",
                parent=pop,
            )
            return
        confirmado["ok"] = True
        pop.destroy()

    frame_botoes = ttk.Frame(pop, padding=(12, 4, 12, 12))
    frame_botoes.pack(fill="x")
    ttk.Button(frame_botoes, text="Cancelar", command=pop.destroy).pack(side="right", padx=(6, 0))
    ttk.Button(frame_botoes, text="✅ Confirmar Células Selecionadas", command=confirmar_selecoes).pack(side="right")

    atualizar_titulos_e_resumo()
    pop.wait_window()
    return selecoes_temp if confirmado["ok"] else None


def selecionar_periodo_e_celulas(root, caminho_original, indice_mes_base, ano_base):
    ## Janela principal de configuração: datas de início/fim + seleção visual de células por aba. ##
    abas = ler_celulas_planilha(caminho_original)
    resultado = {"inicio": None, "fim": None, "selecoes_por_aba": detectar_sugestoes_por_aba(abas)}

    total_ini = ano_base * 12 + indice_mes_base + 1
    data_ini_padrao = date(total_ini // 12, (total_ini % 12) + 1, 1)

    total_fim = ano_base * 12 + indice_mes_base + 11
    ano_fim_p, mes_fim_p = total_fim // 12, (total_fim % 12) + 1
    data_fim_padrao = date(ano_fim_p, mes_fim_p, calendar.monthrange(ano_fim_p, mes_fim_p)[1])

    janela = tk.Toplevel(root)
    janela.title("Período e Seleção de Células por Aba")
    janela.resizable(False, False)
    janela.attributes("-topmost", True)
    _centralizar_janela(janela, 560, 390)

    frame = ttk.Frame(janela, padding=16)
    frame.pack(expand=True, fill="both")

    ttk.Label(frame, text=f"Arquivo base: {caminho_original.name}", font=("Segoe UI", 9, "bold")).pack(
        anchor="w", pady=(0, 10)
    )

    frame_datas = ttk.LabelFrame(frame, text=" 1. Período (Início e Fim) ", padding=10)
    frame_datas.pack(fill="x", pady=(0, 10))

    ttk.Label(frame_datas, text="Data de Início:", font=("Segoe UI", 9, "bold")).grid(
        row=0, column=0, sticky="w", padx=(0, 10), pady=4
    )
    entry_inicio = ttk.Entry(frame_datas, width=15, font=("Segoe UI", 10))
    entry_inicio.grid(row=0, column=1, sticky="w", pady=4)
    entry_inicio.insert(0, data_ini_padrao.strftime("%d/%m/%Y"))
    entry_inicio.bind("<KeyRelease>", lambda e: formatar_digitacao_data(e, entry_inicio))
    ttk.Button(
        frame_datas, text="📅 Calendário", command=lambda: abrir_calendario_popup(janela, entry_inicio)
    ).grid(row=0, column=2, padx=(8, 0), pady=4)

    ttk.Label(frame_datas, text="Data de Fim:", font=("Segoe UI", 9, "bold")).grid(
        row=1, column=0, sticky="w", padx=(0, 10), pady=4
    )
    entry_fim = ttk.Entry(frame_datas, width=15, font=("Segoe UI", 10))
    entry_fim.grid(row=1, column=1, sticky="w", pady=4)
    entry_fim.insert(0, data_fim_padrao.strftime("%d/%m/%Y"))
    entry_fim.bind("<KeyRelease>", lambda e: formatar_digitacao_data(e, entry_fim))
    ttk.Button(
        frame_datas, text="📅 Calendário", command=lambda: abrir_calendario_popup(janela, entry_fim)
    ).grid(row=1, column=2, padx=(8, 0), pady=4)

    frame_cel = ttk.LabelFrame(frame, text=" 2. Células do Valor Total (Até 1 célula por Aba) ", padding=10)
    frame_cel.pack(expand=True, fill="both", pady=(0, 12))

    lbl_celula = ttk.Label(frame_cel, text="", font=("Segoe UI", 9), justify="left")
    lbl_celula.pack(anchor="w", pady=(0, 8))

    def atualizar_resumo_celula():
        selecoes = resultado["selecoes_por_aba"]
        if selecoes:
            linhas_txt = [
                f"• Aba '{selecoes[i]['nome_aba']}': Célula {selecoes[i]['coord']} ({selecoes[i]['descricao']}) → {formatar_moeda_brl(selecoes[i]['valor'])}"
                for i in sorted(selecoes)
            ]
            lbl_celula.configure(text="\n".join(linhas_txt), foreground="#0b6623")
        else:
            lbl_celula.configure(
                text="Nenhuma célula selecionada. Clique no botão abaixo para escolher nas abas.",
                foreground="#b35900",
            )

    def escolher_na_grade():
        novas = abrir_grade_visual_planilha(janela, abas, resultado["selecoes_por_aba"])
        if novas is not None:
            resultado["selecoes_por_aba"] = novas
            atualizar_resumo_celula()

    ttk.Button(
        frame_cel,
        text="🔍 Abrir Planilha e Selecionar Célula(s) nas Abas",
        command=escolher_na_grade,
    ).pack(anchor="w")

    atualizar_resumo_celula()

    def confirmar(*_):
        try:
            dt_ini = interpretar_data(entry_inicio.get())
            dt_fim = interpretar_data(entry_fim.get())
        except Exception as e:
            messagebox.showerror("Data inválida", str(e), parent=janela)
            return
        if dt_fim < dt_ini:
            messagebox.showerror("Período inválido", "A Data de Fim não pode ser menor que a Data de Início.", parent=janela)
            return
        if not resultado["selecoes_por_aba"]:
            messagebox.showwarning(
                "Selecione ao menos uma célula",
                "Escolha a célula do Valor Total em pelo menos uma aba antes de continuar.",
                parent=janela,
            )
            return
        resultado["inicio"] = dt_ini
        resultado["fim"] = dt_fim
        janela.destroy()

    frame_botoes = ttk.Frame(frame)
    frame_botoes.pack(fill="x")
    ttk.Button(frame_botoes, text="Cancelar", command=janela.destroy).pack(side="right", padx=(6, 0))
    ttk.Button(frame_botoes, text="Confirmar e Gerar", command=confirmar).pack(side="right")

    janela.bind("<Return>", confirmar)
    janela.bind("<Escape>", lambda _: janela.destroy())
    janela.wait_window()

    if resultado["inicio"] and resultado["fim"]:
        lista_celulas = [resultado["selecoes_por_aba"][i] for i in sorted(resultado["selecoes_por_aba"])]
        return resultado["inicio"], resultado["fim"], lista_celulas
    return None


def iniciar_interface():
    root = tk.Tk()
    root.withdraw()

    prosseguir = messagebox.askokcancel(
        title="AVISO",
        message=(
            "• Antes de continuar, feche o LibreOffice/Excel para evitar erros na geração dos PDFs.\n"
            "• Selecione sempre um arquivo que seja de um mês completo. NÃO ESCOLHA UM MÊS COM VALORES FALTANDO.\n"
            "• Revise sempre os arquivos gerados.\n"
            "• VOCÊ É O ÚNICO RESPONSÁVEL PELO USO DESSA APLICAÇÃO.\n"
            "Deseja prosseguir?"
        ),
        icon="warning",
    )
    if not prosseguir:
        return

    caminho_str = filedialog.askopenfilename(
        title="Selecione a planilha base (.ods ou .xlsx)",
        filetypes=[("Planilhas (ODS e Excel)", "*.ods *.xlsx"), ("ODS", "*.ods"), ("Excel", "*.xlsx")],
    )
    if not caminho_str:
        return

    caminho_original = Path(caminho_str)
    info_arquivo = extrair_info_nome_arquivo(caminho_original)
    if not info_arquivo:
        messagebox.showerror(
            "Formato de nome inválido",
            f"O nome do arquivo não segue o padrão esperado:\n"
            f"'Nome - MES - ANO_nome_pasta'\n\n"
            f"Arquivo selecionado:\n{caminho_original.name}",
        )
        return

    escolha = selecionar_periodo_e_celulas(
        root, caminho_original, info_arquivo["indice_inicial"], info_arquivo["ano_original"]
    )
    if not escolha:
        return
    data_inicio, data_fim, lista_celulas_alvo = escolha

    janela_aguarde = criar_janela_aguarde(root)
    try:
        resumo = processar_periodo(
            caminho_original,
            info_arquivo,
            data_inicio,
            data_fim,
            callback_progresso=janela_aguarde.update,
            celula_alvo=lista_celulas_alvo,
            alterar_planilha=True,
        )
    except Exception as e:
        if janela_aguarde.winfo_exists():
            janela_aguarde.destroy()
        messagebox.showerror("Erro", str(e))
        return
    finally:
        if janela_aguarde.winfo_exists():
            janela_aguarde.destroy()

    resumo_abas = "\n".join(
        f"• Aba '{c['nome_aba']}': {c['coord']} ({formatar_moeda_brl(c['valor'])})"
        for c in lista_celulas_alvo
    )
    messagebox.showinfo(
        "Concluído",
        f"Período selecionado: {data_inicio.strftime('%d/%m/%Y')} a {data_fim.strftime('%d/%m/%Y')}\n\n"
        f"Células alteradas por aba:\n{resumo_abas}\n\n"
        f"Planilhas criadas: {resumo['arquivos_criados']} | Puladas: {resumo['arquivos_pulados']}\n"
        f"PDFs gerados: {resumo['pdfs_movidos']}\n\n"
        f"Conversão de PDF via: {resumo['metodo_usado']}",
    )


selecionar_periodo = selecionar_periodo_e_celulas
gerar_copias_anuais = iniciar_interface

if __name__ == "__main__":
    iniciar_interface()
