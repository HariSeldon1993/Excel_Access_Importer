# Excel_Access_Importer - V1.0.0
# 
# IMPORTAÇÕES
# 
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
import win32com.client as win32
import pandas as pd
from datetime import datetime
import os

# ---------------------------------------------------------------------------
# LOGGER
# ---------------------------------------------------------------------------
class Logger:
    def __init__(self, text_widget):
        self.text = text_widget

    def write(self, msg):
        if not msg:
            return
        self.text.configure(state=tk.NORMAL)
        self.text.insert(tk.END, msg)
        self.text.see(tk.END)
        self.text.configure(state=tk.DISABLED)
        self.text.update_idletasks()

    def log(self, msg):
        self.write(msg + "\n")

# ---------------------------------------------------------------------------
# FORMATADOR DE DATA PARA CHAVE
# ---------------------------------------------------------------------------
def fmt_pt_datetime(value):
    if value is None:
        return ''
    s = str(value).strip()
    if not s:
        return ''
    dt = pd.to_datetime(s, dayfirst=True, errors='coerce')
    if pd.isna(dt):
        return s
    return dt.strftime('%d/%m/%Y %H:%M:%S')

def make_key(chamado, prazo):
    prazo_norm = fmt_pt_datetime(prazo)
    return f"{(chamado or '').strip()}|{prazo_norm}"

# ---------------------------------------------------------------------------
# ACCESS HELPER (Mantém Access aberto uma única vez)
# ---------------------------------------------------------------------------
class AccessHelper:
    def __init__(self, db_path):
        self.access = win32.Dispatch('Access.Application')
        self.db = self.access.DBEngine.OpenDatabase(db_path)

    def get_status(self, chave):
        sql = (
            f"SELECT STATUS FROM Tabela1 "
            f"WHERE Trim(CStr([Chave Chamado])) = '{chave.replace("'", "''")}'"
        )
        rs = self.db.OpenRecordset(sql)
        status_val = None
        if not rs.EOF:
            status_val = rs.Fields('Status').Value
        rs.Close()
        return status_val

    def update_finalizado(self, chave):
        sql = (
            f"UPDATE Tabela1 SET Status = 'ADIANTAR', [Saída] = NULL "
            f"WHERE Trim(CStr([Chave Chamado])) = '{chave.replace("'", "''")}'"
        )
        self.db.Execute(sql)

    def close(self):
        self.db.Close()
        self.access.Quit()

# ---------------------------------------------------------------------------
# CARREGAR MAPA {CHAVE -> qtd}
# ---------------------------------------------------------------------------
def carregar_mapa_central(db_path, logger):
    logger.log('Conectando ao Access para carregar mapa...')
    access = win32.Dispatch('Access.Application')
    db = access.DBEngine.OpenDatabase(db_path)
    sql = (
        "SELECT Trim(CStr([Chave Chamado])) AS chave, Count(*) AS qtd "
        "FROM Tabela1 GROUP BY Trim(CStr([Chave Chamado]));"
    )
    rs = db.OpenRecordset(sql)
    mapa = {}
    if not rs.EOF:
        rs.MoveFirst()
        while not rs.EOF:
            chave = rs.Fields('chave').Value
            qtd = rs.Fields('qtd').Value or 0
            mapa[str(chave).strip()] = int(qtd)
            rs.MoveNext()
    rs.Close()
    db.Close()
    access.Quit()
    logger.log(f"Mapa carregado: {len(mapa)} chaves encontradas.")
    return mapa

# ---------------------------------------------------------------------------
# INSERIR NOVOS REGISTROS
# ---------------------------------------------------------------------------
def inserir_novos(db_path, candidatos, logger):
    if not candidatos:
        logger.log('Nenhum candidato para inserir.')
        return 0

    access = win32.Dispatch('Access.Application')
    db = access.DBEngine.OpenDatabase(db_path)
    inseridos = 0
    data_import = datetime.now().strftime('%d/%m/%Y %H:%M:%S')

    try:
        for item in candidatos:
            sql = (
                f"INSERT INTO Tabela1 (Queue, Nome, Entrada, Prazo, OBS, Status, DOC, [Chave Chamado], [Data Importação]) "
                f"VALUES ("
                f"'{item['Queue'].replace("'", "''")}', "
                f"'{item['Nome'].replace("'", "''")}', "
                f"'{item['DataEntrada']}', "
                f"'{item['Prazo']}', "
                f"'{item['Obs'].replace("'", "''")}', "
                f"'{item['Status'].replace("'", "''")}', "
                f"'{item['Doc'].replace("'", "''")}', "
                f"'{item['Chave'].replace("'", "''")}', "
                f"'{data_import}'"
                f")"
            )
            logger.log(sql)
            db.Execute(sql)
            inseridos += 1
    finally:
        db.Close()
        access.Quit()

    logger.log(f'Inserção concluída: {inseridos} registro(s).')
    return inseridos

# ---------------------------------------------------------------------------
# APLICAÇÃO TKINTER
# ---------------------------------------------------------------------------
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title('Excel - Access Importer')
        self.geometry('700x500')
        self.db_path = tk.StringVar()
        self.xlsx_path = tk.StringVar()
        self.sheet_name = tk.StringVar()
        self.mapa = {}
        self.candidatos = []
        self._build_ui()

    def _build_ui(self):
        pad = {'padx': 6, 'pady': 4}
        frm = ttk.Frame(self)
        frm.pack(fill=tk.BOTH, expand=True)

        ttk.Label(frm, text='Banco Access:').grid(row=0, column=0, sticky='w', **pad)
        ttk.Entry(frm, textvariable=self.db_path, width=80).grid(row=0, column=1, **pad)
        ttk.Button(frm, text='Selecionar', command=self._pick_db).grid(row=0, column=2, **pad)

        ttk.Label(frm, text='Planilha Excel:').grid(row=1, column=0, sticky='w', **pad)
        ttk.Entry(frm, textvariable=self.xlsx_path, width=80).grid(row=1, column=1, **pad)
        ttk.Button(frm, text='Selecionar', command=self._pick_xlsx).grid(row=1, column=2, **pad)

        ttk.Label(frm, text='Aba:').grid(row=2, column=0, sticky='w', **pad)
        self.cbo_sheet = ttk.Combobox(frm, textvariable=self.sheet_name, state='disabled')
        self.cbo_sheet.grid(row=2, column=1, **pad)
        ttk.Button(frm, text='Atualizar Abas', command=self._refresh_sheets).grid(row=2, column=2, **pad)

        ttk.Button(frm, text='Iniciar', command=self.on_iniciar).grid(row=3, column=0, columnspan=3, **pad)

        ttk.Label(frm, text='Logs:').grid(row=4, column=0, sticky='w', **pad)
        logf = ttk.Frame(frm)
        logf.grid(row=5, column=0, columnspan=3, sticky='nsew', **pad)
        frm.rowconfigure(5, weight=1)

        self.txt_log = tk.Text(logf, wrap='word', state='disabled')
        vsb = ttk.Scrollbar(logf, orient='vertical', command=self.txt_log.yview)
        self.txt_log.configure(yscrollcommand=vsb.set)
        self.txt_log.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)

        self.sidebar_logger = Logger(self.txt_log)
        self.sidebar_logger.log('Pronto.')

    def _pick_db(self):
        p = filedialog.askopenfilename(filetypes=[('Access DB', '*.accdb;*.mdb')])
        if p:
            self.db_path.set(p)

    def _pick_xlsx(self):
        p = filedialog.askopenfilename(filetypes=[('Excel', '*.xlsx')])
        if p:
            self.xlsx_path.set(p)
            self._refresh_sheets()

    def _refresh_sheets(self):
        try:
            x = self.xlsx_path.get().strip()
            if not os.path.exists(x):
                messagebox.showwarning('Atenção', 'Arquivo inválido.')
                return
            xfile = pd.ExcelFile(x, engine='openpyxl')
            sheets = xfile.sheet_names
            self.cbo_sheet.configure(state='readonly', values=sheets)
        except Exception as e:
            self.sidebar_logger.log(f"Erro: {e}")

    def on_iniciar(self):
        if not self._validar():
            return

        if not messagebox.askyesno('Confirmar', 'Iniciar análise?'):
            return

        self.sidebar_logger.log('Carregando mapa do Access...')
        self.mapa = carregar_mapa_central(self.db_path.get(), self.sidebar_logger)

        self.sidebar_logger.log('Abrindo Access em instância única para leitura...')
        helper = AccessHelper(self.db_path.get())

        df = pd.read_excel(self.xlsx_path.get(), sheet_name=self.sheet_name.get(), engine='openpyxl', dtype=str)

        for col in ['EXISTE', 'QTD', 'CHAVE QUEUE', 'STATUS_CHANGE']:
            if col not in df.columns:
                df[col] = None

        existe_vals, qtd_vals, chave_vals, status_vals = [], [], [], []
        candidatos = []
        chaves_follow = [] # NOVO: armazena chaves FINALIZADO

        col_queue = df.columns[0]
        col_nome = df.columns[1]
        col_dt = df.columns[2]        
        col_prazo = df.columns[3]
        col_doc = df.columns[6]
        col_obs = df.columns[7]

        for _, row in df.iterrows():
            queue = str(row[col_queue]).strip() if pd.notna(row[col_queue]) else ''
            nome = str(row[col_nome]).strip() if pd.notna(row[col_nome]) else ''            
            dtent = row[col_dt]
            prev = row[col_prazo]
            doc = str(row[col_doc]).strip() if pd.notna(row[col_doc]) else ''
            obs = str(row[col_obs]).strip() if pd.notna(row[col_obs]) else ''
            status = 'ADIANTAR'

            chave = make_key(queue, prev)
            qtd = self.mapa.get(chave.strip(), 0)
            existe = 'sim' if qtd > 0 else 'nao'

            existe_vals.append(existe)
            qtd_vals.append(qtd)
            chave_vals.append(chave)

            follow_flag = ''
            if qtd > 0:
                st = helper.get_status(chave)
                if st and str(st).strip().upper() == 'FINALIZADO':
                    follow_flag = 'COBRAR'
                    chaves_follow.append(chave)

            status_vals.append(follow_flag)

            if qtd == 0:
                candidatos.append({
                    
                    'Queue': queue,
                    'Nome': nome,
                    'DataEntrada': dtent,                    
                    'Prazo': fmt_pt_datetime(prev),
                    'Obs': obs,
                    'Status': status,
                    'Doc': doc,
                    'Chave': chave
                })

        helper.close()

        df['EXISTE'], df['QTD'], df['CHAVE QUEUE'], df['STATUS_CHANGE'] = existe_vals, qtd_vals, chave_vals, status_vals

        with pd.ExcelWriter(self.xlsx_path.get(), engine='openpyxl', mode='a', if_sheet_exists='replace') as wr:
            df.to_excel(wr, sheet_name=self.sheet_name.get(), index=False)

        self.sidebar_logger.log(f"Análise concluída. FOLLOW encontrados: {len(chaves_follow)}")

        # ---------------------------------------------------------------------------
        # CONFIRMAÇÃO PARA ATUALIZAR FINALIZADO->ADIANTAR
        # ---------------------------------------------------------------------------
        if chaves_follow:
            msg = (
                f"Foram encontrados {len(chaves_follow)} registros FINALIZADO.\n"
                f"Deseja atualizá-los para FAZER e limpar DATA RESPOSTA?"
            )
            if messagebox.askyesno('Atualizar STATUS CHANGE', msg):
                helper2 = AccessHelper(self.db_path.get())
                for chave in chaves_follow:
                    helper2.update_finalizado(chave)
                    self.sidebar_logger.log(f"Atualizado FINALIZADO->FAZER: {chave}")
                helper2.close()
            else:
                self.sidebar_logger.log('Atualização STATUS CHANGE cancelada.')

        # ---------------------------------------------------------------------------
        # INSERÇÃO DE NOVOS
        # ---------------------------------------------------------------------------
        if candidatos and messagebox.askyesno('Inserir', f'Inserir {len(candidatos)} novo(s) registro(s)?'):
            inserir_novos(self.db_path.get(), candidatos, self.sidebar_logger)
        else:
            self.sidebar_logger.log('Nenhuma inserção realizada.')

    def _validar(self):
        if not os.path.exists(self.db_path.get()):
            messagebox.showerror('Erro', 'Banco inválido.')
            return False
        if not os.path.exists(self.xlsx_path.get()):
            messagebox.showerror('Erro', 'Planilha inválida.')
            return False
        if not self.sheet_name.get():
            messagebox.showerror('Erro', 'Selecione uma aba.')
            return False
        return True

if __name__ == '__main__':
    app = App()
    app.mainloop()