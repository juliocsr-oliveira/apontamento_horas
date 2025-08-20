import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import csv
import xlwt
from collections import defaultdict

BRAND_BLUE = "#004aad"  # Azul Grupo Águia Branca
TOTAL_MAX_MIN = 200 * 60  # 200 horas em minutos


def hhmm_to_min(hhmm: str) -> int:
    h, m = hhmm.split(":")
    return int(h) * 60 + int(m)


def min_to_hhmm(total_min: int) -> str:
    h = total_min // 60
    m = total_min % 60
    return f"{h:02d}:{m:02d}"


class TimesheetApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Apontamento de Horas - Grupo Águia Branca")
        self.root.minsize(820, 520)

        # Estrutura de dados: projeto -> [HH:MM, HH:MM, ...]
        self.registros = defaultdict(list)
        self.total_min = 0

        # ====== FUNDO COM DEGRADÊ ======
        self.canvas = tk.Canvas(self.root, highlightthickness=0)
        self.canvas.pack(fill="both", expand=True)
        self.canvas.bind("<Configure>", self._on_resize)

        # Frame de conteúdo por cima do degradê
        self.content = tk.Frame(self.canvas, bg="white", bd=0)
        self.win = self.canvas.create_window(0, 0, anchor="nw", window=self.content)

        # ====== TOPO: CAMPOS ======
        top = tk.Frame(self.content, bg="white")
        top.grid(row=0, column=0, sticky="ew", padx=16, pady=(16, 8))
        top.columnconfigure(3, weight=1)

        # PROJETO (primeira vez Entry, depois Combobox)
        lbl_proj = tk.Label(top, text="PROJETO", bg="white",
                            fg=BRAND_BLUE, font=("Segoe UI", 11, "bold"))
        lbl_proj.grid(row=0, column=0, sticky="w", padx=(0, 8))

        self.projeto_var = tk.StringVar()
        self._projetos_lista = []  # armazena nomes
        # começa como Entry
        self.projeto_widget = ttk.Entry(top, textvariable=self.projeto_var, width=38)
        self.projeto_widget.grid(row=0, column=1, sticky="w")

        # HORAS
        lbl_horas = tk.Label(top, text="HORAS (HH:MM)", bg="white",
                             fg=BRAND_BLUE, font=("Segoe UI", 11, "bold"))
        lbl_horas.grid(row=0, column=2, sticky="w", padx=(24, 8))

        self.horas_var = tk.StringVar()
        self.horas_entry = ttk.Entry(top, textvariable=self.horas_var, width=14)
        self.horas_entry.grid(row=0, column=3, sticky="w")

        # Bloqueia letras e mantém só dígitos e :
        vcmd = (self.root.register(self._validate_horas_input), "%P")
        self.horas_entry.config(validate="key", validatecommand=vcmd)
        self.horas_entry.bind("<KeyRelease>", self._auto_mask_hhmm)
        self.horas_entry.bind("<Return>", lambda e: self.adicionar())

        # Botões
        btns = tk.Frame(top, bg="white")
        btns.grid(row=0, column=4, sticky="e", padx=(16, 0))
        ttk.Button(btns, text="Adicionar", command=self.adicionar).grid(row=0, column=0, padx=(0, 8))
        ttk.Button(btns, text="Exportar CSV", command=lambda: self.exportar("csv")).grid(row=0, column=1, padx=(0, 8))
        ttk.Button(btns, text="Exportar XLS", command=lambda: self.exportar("xls")).grid(row=0, column=2)

        # ====== PRÉ-VISUALIZAÇÃO ======
        mid = tk.Frame(self.content, bg="white")
        mid.grid(row=1, column=0, sticky="nsew", padx=16, pady=8)
        self.content.rowconfigure(1, weight=1)
        self.content.columnconfigure(0, weight=1)

        cols = ("Projeto", "Horas")
        self.tree = ttk.Treeview(mid, columns=cols, show="headings")
        self.tree.heading("Projeto", text="Projeto")
        self.tree.heading("Horas", text="Horas")
        self.tree.column("Projeto", width=240, anchor="w")
        self.tree.column("Horas", anchor="w")

        # Scrollbars
        yscroll = ttk.Scrollbar(mid, orient="vertical", command=self.tree.yview)
        xscroll = ttk.Scrollbar(mid, orient="horizontal", command=self.tree.xview)
        self.tree.configure(yscrollcommand=yscroll.set, xscrollcommand=xscroll.set)

        self.tree.grid(row=0, column=0, sticky="nsew")
        yscroll.grid(row=0, column=1, sticky="ns")
        xscroll.grid(row=1, column=0, sticky="ew")

        mid.rowconfigure(0, weight=1)
        mid.columnconfigure(0, weight=1)

        # ====== RODAPÉ: TOTAL ======
        bottom = tk.Frame(self.content, bg="white")
        bottom.grid(row=2, column=0, sticky="ew", padx=16, pady=(0, 16))
        self.total_label = tk.Label(
            bottom, bg="white", fg="black",
            font=("Segoe UI", 10, "bold"),
            text=f"Total: 00:00 / 200:00"
        )
        self.total_label.pack(anchor="e")

        # Estilo Treeview (cabeçalho mais destacado)
        style = ttk.Style(self.root)
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure("Treeview.Heading", font=("Segoe UI", 10, "bold"), foreground=BRAND_BLUE)
        style.configure("Treeview", rowheight=26)

        # Bind para edição e exclusão
        self.tree.bind("<Double-1>", self.edit_item)
        self.tree.bind("<Delete>", self.delete_item)

        # Botão para importar CSV do Outlook/Teams
        importar_btn = tk.Button(root, text="Importar Outlook", command=self.importar_csv)
        importar_btn.pack(side="left", padx=10, pady=10)

    def importar_csv(self):
        """Importar CSV do Outlook/Teams"""
        file_path = filedialog.askopenfilename(
            title="Selecione o arquivo CSV",
            filetypes=[("CSV Files", "*.csv")]
        )
        if not file_path:
            return

        try:
            with open(file_path, newline="", encoding="utf-8") as csvfile:
                reader = csv.DictReader(csvfile)
                for row in reader:
                    assunto = row.get("Assunto") or row.get("Subject") or "Reunião"
                    duracao = row.get("Duração") or row.get("Duration") or "00:00"
                    self.tree.insert("", "end", values=(assunto, duracao))
            messagebox.showinfo("Sucesso", "Dados importados com sucesso!")
        except Exception as e:
            messagebox.showerror("Erro", f"Falha ao importar CSV:\n{e}")

    def edit_item(self, event):
        """Editar célula do Treeview"""
        item_id = self.tree.focus()
        if not item_id:
            return
        col = self.tree.identify_column(event.x)
        col_index = int(col.replace("#", "")) - 1
        valores = list(self.tree.item(item_id, "values"))

        top = tk.Toplevel(self.root)
        top.title("Editar Registro")
        top.geometry("300x250")

        tk.Label(top, text="Editar projeto:").pack(pady=5)
        entry = tk.Entry(top)
        entry.insert(0, valores[col_index])
        entry.pack(pady=5)

        tk.Label(top, text="Editar horas:").pack(pady=5)
        entry = tk.Entry(top)
        entry.insert(0, valores[col_index])
        entry.pack(pady=5)

        def salvar():
            valores[col_index] = entry.get().strip()
            self.tree.item(item_id, values=valores)
            top.destroy()

        tk.Button(top, text="Salvar", command=salvar).pack(pady=10)

    def delete_item(self, event=None):
        """Excluir item selecionado"""
        item_id = self.tree.focus()
        if item_id:
            self.tree.delete(item_id)


    # ========= GRADIENTE E RESPONSIVIDADE =========
    def _on_resize(self, event=None):
        w = self.canvas.winfo_width()
        h = self.canvas.winfo_height()
        self.canvas.coords(self.win, 0, 0)
        self.canvas.itemconfig(self.win, width=w, height=h)
        self._draw_gradient(w, h)

    def _draw_gradient(self, width, height):
        self.canvas.delete("grad")
        # De branco (#FFFFFF) para BRAND_BLUE
        r1, g1, b1 = (255, 255, 255)
        r2, g2, b2 = (int(BRAND_BLUE[1:3], 16), int(BRAND_BLUE[3:5], 16), int(BRAND_BLUE[5:7], 16))
        for i in range(height):
            r = int(r1 + (r2 - r1) * (i / max(1, height)))
            g = int(g1 + (g2 - g1) * (i / max(1, height)))
            b = int(b1 + (b2 - b1) * (i / max(1, height)))
            color = f"#{r:02x}{g:02x}{b:02x}"
            self.canvas.create_line(0, i, width, i, fill=color, tags="grad")

    # ========= ENTRADA HORAS =========
    def _validate_horas_input(self, proposed: str) -> bool:
        """
        Permite apenas dígitos e no máximo um ':'.
        Limita comprimento a 5 (HH:MM) e permite vazio (para apagar).
        """
        if proposed == "":
            return True
        if len(proposed) > 5:
            return False
        # Só dígitos e ':'
        if not all(ch.isdigit() or ch == ":" for ch in proposed):
            return False
        # Máximo um ':'
        if proposed.count(":") > 1:
            return False
        return True

    def _auto_mask_hhmm(self, event=None):
        """
        Autoinsere ':' ao digitar 4 dígitos (ex.: 0930 -> 09:30).
        Não mexe se já houver ':'.
        """
        val = self.horas_var.get()
        if ":" not in val:
            digits = "".join(ch for ch in val if ch.isdigit())
            if len(digits) == 4:
                self.horas_var.set(f"{digits[:2]}:{digits[2:]}")
            else:
                self.horas_var.set(digits[:4])

    # ========= LÓGICA PRINCIPAL =========
    def adicionar(self):
        projeto = self.projeto_var.get().strip()
        hora = self.horas_var.get().strip()

        if not projeto:
            messagebox.showwarning("Aviso", "Informe o projeto.")
            return
        if not hora or ":" not in hora:
            messagebox.showwarning("Aviso", "Informe as horas no formato HH:MM.")
            return

        # Validar HH:MM
        try:
            h, m = map(int, hora.split(":"))
        except ValueError:
            messagebox.showerror("Erro", "Formato inválido. Use HH:MM.")
            return
        if not (0 <= h <= 23 and 0 <= m <= 59):
            messagebox.showerror("Erro", "Hora inválida. Permitido de 00:01 a 23:59.")
            return
        if h == 0 and m == 0:
            messagebox.showerror("Erro", "Hora não pode ser 00:00.")
            return

        # Validar limite total 200:00
        minutos = h * 60 + m
        if self.total_min + minutos > TOTAL_MAX_MIN:
            resto = TOTAL_MAX_MIN - self.total_min
            messagebox.showerror(
                "Limite excedido",
                f"Inclusão excede 200:00.\nRestante disponível: {min_to_hhmm(resto)}."
            )
            return

        # Armazenar
        self.registros[projeto].append(f"{h:02d}:{m:02d}")
        self.total_min += minutos

        # Atualizar preview e total
        self._atualizar_tree()
        self.total_label.config(text=f"Total: {min_to_hhmm(self.total_min)} / 200:00")

        # Transformar campo Projeto em Combobox após primeira inclusão
        if not isinstance(self.projeto_widget, ttk.Combobox):
            parent = self.projeto_widget.master
            self.projeto_widget.destroy()
            self.projeto_widget = ttk.Combobox(parent, textvariable=self.projeto_var, values=sorted(self.registros.keys()), width=38, state="normal")
            self.projeto_widget.grid(row=0, column=1, sticky="w")
        else:
            # Atualiza opções da combobox
            valores = sorted(self.registros.keys())
            self.projeto_widget["values"] = valores

        # Limpar campos
        self.projeto_var.set("")
        self.horas_var.set("")

    def _atualizar_tree(self):
        # Recria preview: uma linha por projeto, col2 = lista de horas
        for iid in self.tree.get_children():
            self.tree.delete(iid)
        for proj in sorted(self.registros.keys()):
            lista_horas = ", ".join(self.registros[proj])
            self.tree.insert("", "end", values=(proj, lista_horas))

    # ========= EXPORTAÇÃO =========
    def exportar(self, tipo: str):
        if not self.registros:
            messagebox.showwarning("Aviso", "Não há registros para exportar.")
            return

        # Montar tabela: Projeto | Hora 1 | Hora 2 | ...
        max_cols = max(len(v) for v in self.registros.values())
        header = ["Projeto"] + [f"Hora {i+1}" for i in range(max_cols)]
        linhas = []
        for proj in sorted(self.registros.keys()):
            horas = self.registros[proj]
            linha = [proj] + horas + [""] * (max_cols - len(horas))
            linhas.append(linha)

        if tipo == "csv":
            path = filedialog.asksaveasfilename(
                defaultextension=".csv",
                filetypes=[("CSV", "*.csv")],
                title="Salvar como CSV"
            )
            if not path:
                return
            with open(path, "w", newline="", encoding="utf-8") as f:
                w = csv.writer(f)
                w.writerow(header)
                w.writerows(linhas)
            messagebox.showinfo("Sucesso", f"CSV salvo em:\n{path}")

        elif tipo == "xls":
            path = filedialog.asksaveasfilename(
                defaultextension=".xls",
                filetypes=[("Excel 97-2003", "*.xls")],
                title="Salvar como XLS"
            )
            if not path:
                return
            wb = xlwt.Workbook()
            ws = wb.add_sheet("Horas")
            # Estilo cabeçalho
            header_style = xlwt.easyxf("font: bold on, colour white; align: horiz center; pattern: pattern solid, fore_colour ocean_blue;")
            default_style = xlwt.easyxf("align: horiz left;")
            # Cabeçalho
            for c, val in enumerate(header):
                ws.write(0, c, val, header_style)
                ws.col(c).width = 4000 if c == 0 else 3000
            # Linhas
            for r, linha in enumerate(linhas, start=1):
                for c, val in enumerate(linha):
                    ws.write(r, c, val, default_style)
            wb.save(path)
            messagebox.showinfo("Sucesso", f"XLS salvo em:\n{path}")

            


if __name__ == "__main__":
    root = tk.Tk()
    app = TimesheetApp(root)
    root.mainloop()
