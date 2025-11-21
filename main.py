import pandas as pd
from openpyxl import load_workbook
from openpyxl.styles import PatternFill
from tkinter import Tk, Button, Label, filedialog, messagebox
from datetime import datetime
import os
import win32com.client
import traceback
import jpype
import jpype.imports
from jpype.types import *

calm_path = None
schedule_path = None

USERNAME_EMAIL_MAP = {
    "ACM-CM-Luciano Carvalho": "luciano.carvalho@sprogroup.com.br",
    "FI-José Augusto Santos Albuquerque": "jose.albuquerque@sprogroup.com.br",
    "FI-Marcos Magri": "marco.magri@spro.com.br",
    "ACM-SD-Luis Figueira": "luis.figueira@sprogroup.com.br",
    "ACM-MM-PauloBoniatti": "paulo.boniatti@sprogroup.com.br",
    "ACM-MM-Maria Carolina Batista": "maria.batista@spro.com.br",
    "TRM-Jair da Silva Gonçalves Junior": "jair.goncalves@spro.com.br",
    "MM-Flavio Augusto Casali de Souza": "flavio.casali@spro.com.br",
    "ACM-Andrea Frohlich": "andrea.frohlich@spro.com.br",
    "PM-Luciane": "lucianne.lobo@spro.com.br",
    "MM-Luiz Gustavo Staniaski Ramos": "luiz.ramos@spro.com.br",
    "PP-Horacio Soter Corrêa": "horacio.correa@spro.com.br",
    "SD-Leonardo Dorneles": "leonardo.dornelles@spro.com.br",
    "TM-Wellington Moraes de Oliveira": "wellington.oliveira@spro.com.br",
    "CO-Eduardo-Krauss": "eduardo.krauss@sprogroup.com.br",
    "ACM-SD-Ana Cristina Teixeira de Azevedo": "ana.azevedo@sprogroup.com.br",
    "MM-Marlon Mattos Zeferino": "marlon.zeferino@spro.com.br",
    "ACM-Nathalia": "nathalia.marinho@sprogroup.com.br",
    "MM-Ana Paula Luz": "ana.luz@spro.com.br",
    "MM-Priscila de Lima David do Santos": "priscila.santos@spro.com.br",
    "MM-Lucas Ludovico Sançao Pinto": "lucas.ludovico@spro.com.br",
    "SD-Ana Tanaka": "ana.tanaka@spro.com.br",
    "SD-Douglas Tanaka": "douglas.tanaka@spro.com.br",
    "FI-Priscila Calor": "priscila.calor@spro.com.br",
    "ACM-Juliane Marion": "juliane.marion@sprogroup.com.br",
    "TM-Ednilson": "edinilson.dias@spro.com.br",
    "ACM-PauloBoniatti": "paulo.boniatti@sprogroup.com.br",
    "TEC-Arq-Sergio Pereira": "sergio.pereira@sprogroup.com.br",
    "PS-Paulo da Silva": "paulo.spro@3tentos.com.br",
    "ACM-Ana Cristina Teixeira de Azevedo": "ana.azevedo@sprogroup.com.br",
    "ACM-Nathalia Marinho": "nathalia.marinho@sprogroup.com.br",
    "ACM-Luis Figueira": "luis.figueira@sprogroup.com.br",
    "ACM-Maria Carolina Batista": "maria.batista@spro.com.br",
    "ACM-Leonardo Silva": "leonardo.silva@spro.com.br",
    "ACM-Mayara Geiser": "mayara.geiser@spro.com.br",
    "ACM-Emanuel Oliveira": "emanuel.oliveira@spro.com.br",
    "ACM-Mayara Geiser[70%]": "mayara.geiser@spro.com.br",
    "ACM-Leonardo Silva[70%]": "leonardo.silva@spro.com.br",
    # "SD-Max Roger": "",
    

    "3TENTOS-Claudia Menzen": "claudia.menzen@3tentos.com.br",
    "3TENTOS-Marisa Wojciechowski": "marisa.wojciechowski@3tentos.com.br",
    "3TENTOS-Gabriel Giessler": "gabriel.giessler@3tentos.com.br",
    "3TENTOS-Giovana Frada": "giovana.frada@3tentos.com.br",
    "3TENTOS-Leticia Moura": "leticia.moura@3tentos.com.br",
    "3TENTOS-Indiara Schimanko": "indiara.schimanko@3tentos.com.br",
    "3TENTOS-Lidiane Goncalves": "lidiane.goncalves@3tentos.com.br",
    "3TENTOS-Victor Mattioni": "victor.mattioni@3tentos.com.br",
    "3TENTOS-Josimar Rosa": "josimar.rosa@3tentos.com.br",
    "3TENTOS-Gustavo Ristow":"gustavo.ristow@3tentos.com.br",
    "3TENTOS-Elis Bueno": "elis.bueno@3tentos.com.br",
    "3TENTOS-Dieni Meggolaro": "dieni.meggolaro@3tentos.com.br",
    "3TENTOS-Hahn Anete": "anete.hahn@3tentos.com.br",
    "3TENTOS-Elias Lampert": "elias.lampert@3tentos.com.br",
    "3TENTOS-Tamires Bandeira": "tamires.bandeira@3tentos.com.br",
    "3TENTOS-Angelica Iske": "angelica.iske@3tentos.com.br",
    "3TENTOS-Pedro Lugli Dalessio": "pedro.lugli@3tentos.com.br",
    "3TENTOS-Melissa Bizzani": "melissa.bizzani@3tentos.com.br",
    "3TENTOS-Mauricio Madruga": "mauricio.madruga@3tentos.com.br",
    "3TENTOS-Felipe Benedito": "felipe.benedito@3tentos.com.br",
    "3TENTOS-Luciano Mendes": "luciano.mendes@3tentos.com.br",
    "3TENTOS-Graziely Portella": "graziely.portella@3tentos.com.br",
    "3Tentos-Marcella Maciel": "marcella.maciel@3tentos.com.br",
    "3Tentos-Michel Goettems": "michel.goettems@3tentos.com.br",
    "3Tentos-Daniel Peres": "daniel.peres@3tentos.com.br",
    "3Tentos-Everton Fracaro": "everton.fracaro@3tentos.com.br",
    "3Tentos-Adriano Nicoletti": "adriano.nicoletti@3tentos.com.br",
    "3Tentos-Lucas Mainardi": "lucas.mainardi@3tentos.com.br",
    "3Tentos-Beto Terra": "beto.terra@3tentos.com.br",
    "3TENTOS-Glaucia Padilha": "glaucia.padilha@3tentos.com.br",
    "3TENTOS-Helio Bilibio": "helio.bilibio@3tentos.com.br",
    "3TENTOS-Gustavo Martins Oliveira": "gustavo.moliveira@3tentos.com.br"
}

def convert_date_ptbr(date_str):
    if pd.isna(date_str) or str(date_str).strip() == "":
        return ""
    
    date_str = str(date_str).strip()

    # Handle format like "Seg 08/12/25" or "Qua 03/01/2026"
    try:
        # Remove weekday (e.g., "Seg", "Ter", etc.)
        parts = date_str.split(" ")
        if len(parts) == 2:
            date_str = parts[1]
        elif len(parts) == 3:
            date_str = parts[1]  # e.g., "Seg 08/12/25 00:00"

        # Try parsing DD/MM/YY
        dt = datetime.strptime(date_str, "%d/%m/%y")
        return dt.strftime("%Y-%m-%d")
    except:
        pass

    # Handle old textual format like "12 março 2025" or "12 março 2025 14:00"
    meses = {
        "janeiro": "January", "fevereiro": "February", "março": "March",
        "abril": "April", "maio": "May", "junho": "June",
        "julho": "July", "agosto": "August", "setembro": "September",
        "outubro": "October", "novembro": "November", "dezembro": "December"
    }
    try:
        for pt, en in meses.items():
            if pt in date_str.lower():
                date_str = date_str.lower().replace(pt, en)
        try:
            dt = datetime.strptime(date_str.strip(), "%d %B %Y %H:%M")
        except:
            dt = datetime.strptime(date_str.strip(), "%d %B %Y")
        return dt.strftime("%Y-%m-%d")
    except:
        return ""


def normalize_ids(series):
    return (series.astype(str)
            .str.strip()
            .str.replace(r"\.0$", "", regex=True)
            .str.replace(r"\s+", "", regex=True)
            .replace("nan", ""))


def map_username_to_email(username_str):
    if pd.isna(username_str) or str(username_str).strip() == "":
        return ""
    usernames = [u.strip() for u in str(username_str).split(',')]
    for username in usernames:
        if username in USERNAME_EMAIL_MAP:
            return USERNAME_EMAIL_MAP[username]
    return ""

def update_files():
    global calm_path, schedule_path
    if not calm_path or not schedule_path:
        messagebox.showerror("Erro", "Selecione os dois arquivos primeiro.")
        return

    try:
        calm_sheets = pd.read_excel(calm_path, sheet_name=None, dtype=str)
        first_sheet_name = list(calm_sheets.keys())[0]
        df_calm = calm_sheets[first_sheet_name]
        df_sched = pd.read_excel(schedule_path, dtype=str)

        sched_id = "External ID"
        sched_name = "Nome da Tarefa"
        sched_start = "Início"
        sched_finish = "Término"
        sched_scope = "Escopo"
        sched_work = "Trabalho"
        sched_resources = "Nomes dos recursos"
        sched_timebox = "Sprint Calculada"

        calm_id = "External Reference ID"
        calm_title = "Title"
        calm_start = "Start"
        calm_finish = "Planned Completion"
        calm_scope = "Scope"
        calm_work = "Effort (Hours)"
        calm_responsible = "Responsible"
        calm_timebox = "Timebox"

        # Normalizar IDs
        df_sched[sched_id] = normalize_ids(df_sched[sched_id])
        df_calm[calm_id] = normalize_ids(df_calm[calm_id])

        # Criar dicionários de referência
        names = df_sched.set_index(sched_id)[sched_name].astype(str).str.strip().to_dict()
        starts = df_sched.set_index(sched_id)[sched_start].to_dict()
        finishes = df_sched.set_index(sched_id)[sched_finish].to_dict()
        scopes = df_sched.set_index(sched_id)[sched_scope].astype(str).to_dict()
        works = df_sched.set_index(sched_id)[sched_work].astype(str).to_dict()
        resources = df_sched.set_index(sched_id)[sched_resources].astype(str).to_dict() if sched_resources else {}

        inter = set(df_sched[sched_id]) & set(df_calm[calm_id])
        only_in_sched = set(df_sched[sched_id]) - set(df_calm[calm_id])

        cell_changes = {}
        change_log = []
        updated = []
        error_log = []

        # Log tasks missing in Calm
        for ext in only_in_sched:
            title = names.get(ext, "")
            if title.startswith("["):
                error_log.append({
                    "External ID": ext,
                    "Title": title,
                    "Reason": f"Activity '{title}' needs to be created in calm before updating it. Please create manually this task."
                })

        for date_col in [calm_start, calm_finish]:
            if date_col in df_calm.columns:
                df_calm[date_col] = df_calm[date_col].apply(
                    lambda x: x.strftime("%Y-%m-%d") if isinstance(x, datetime) else str(x).split(" ")[0]
                )

        # Atualizar Calm
        for i, ext in enumerate(df_calm[calm_id]):
            if ext in inter:
                cell_changes[ext] = {}
                row_changed = False

                new_title = names.get(ext, "")
                new_start = convert_date_ptbr(starts.get(ext, ""))
                new_finish = convert_date_ptbr(finishes.get(ext, ""))
                new_scope = scopes.get(ext, "")
                new_work = works.get(ext, "").split(" ")[0].replace(",", ".")
                new_responsible = map_username_to_email(resources.get(ext, ""))
                new_timebox = df_sched.set_index(sched_id)[sched_timebox].astype(str).to_dict().get(ext, "")

                if new_timebox.strip().lower() == "nenhum sprint":
                    new_timebox = str(df_calm.at[i, calm_timebox]).strip()

                # Log unmapped usernames
                if resources.get(ext, "") and new_responsible == "":
                    error_log.append({
                        "External ID": ext,
                        "Title": names.get(ext, ""),
                        "Reason": f"Username '{resources.get(ext, '')}' not found. Please update manually in Calm and ask pmo_transformação to add user email, so it can be updated automatically next time."
                    })

                # Update columns (same as before)
                def check_update(col_name, new_val, convert_num=False):
                    nonlocal row_changed
                    old_val = str(df_calm.at[i, col_name]).strip()
                    if convert_num:
                        try:
                            if round(float(old_val), 2) != round(float(new_val), 2):
                                change_log.append({
                                    "External ID": ext, "Column": col_name,
                                    "Old Value": old_val,
                                    "New Value": str(float(new_val))
                                })
                                df_calm.at[i, col_name] = float(new_val)
                                cell_changes[ext][col_name] = True
                                row_changed = True
                                return
                        except:
                            pass
                    elif old_val != new_val.strip():
                        change_log.append({
                            "External ID": ext, "Column": col_name,
                            "Old Value": old_val, "New Value": new_val
                        })
                        df_calm.at[i, col_name] = new_val
                        cell_changes[ext][col_name] = True
                        row_changed = True
                        return
                    cell_changes[ext][col_name] = False

                if calm_title: check_update(calm_title, new_title)
                if calm_start: check_update(calm_start, new_start)
                if calm_finish: check_update(calm_finish, new_finish)
                if calm_scope: check_update(calm_scope, new_scope)
                if calm_work: check_update(calm_work, new_work, convert_num=True)
                if calm_timebox: check_update(calm_timebox, new_timebox)
                if calm_responsible and new_responsible.strip() != "":
                    check_update(calm_responsible, new_responsible)

                if row_changed:
                    updated.append(ext)

        for col in [calm_start, calm_finish]:
            if col in df_calm.columns:
                df_calm[col] = df_calm[col].apply(
                    lambda x: x.strftime("%Y-%m-%d") if isinstance(x, datetime) else str(x).split(" ")[0]
                )   

        # === OUTPUT FILES ===
        timestamp = datetime.now().strftime("%Y%m%d_%H%M")
        downloads_folder = os.path.join(os.path.expanduser("~"), "Downloads")
        out_path = os.path.join(downloads_folder, f"Calm_updated_{timestamp}.xlsx")

        with pd.ExcelWriter(out_path, engine='openpyxl') as writer:
            for sheet_name, df in calm_sheets.items():
                if sheet_name == first_sheet_name:
                    df_calm.to_excel(writer, sheet_name=sheet_name, index=False)
                else:
                    df.to_excel(writer, sheet_name=sheet_name, index=False)

        wb = load_workbook(out_path)
        ws = wb[first_sheet_name]
        cols = {c.value: i + 1 for i, c in enumerate(ws[1])}
        green = PatternFill(start_color="C6EFCE", end_color="C6EFCE", fill_type="solid")
        yellow = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")

        id_col = cols.get(calm_id)
        title_col = cols.get(calm_title)
        start_col = cols.get(calm_start)
        finish_col = cols.get(calm_finish)
        scope_col = cols.get(calm_scope)
        work_col = cols.get(calm_work)
        responsible_col = cols.get(calm_responsible)

        ids = {}
        if id_col:
            for r in range(2, ws.max_row + 1):
                v = ws.cell(r, id_col).value
                if v:
                    v = str(v).strip().replace(".0", "")
                    ids[v] = r

        for ext in inter:
            row = ids.get(ext)
            if not row or ext not in cell_changes:
                continue
            changes = cell_changes[ext]
            column_mapping = {
                calm_title: title_col,
                calm_start: start_col,
                calm_finish: finish_col,
                calm_scope: scope_col,
                calm_work: work_col,
                calm_responsible: responsible_col,
                calm_timebox: cols.get(calm_timebox)
            }
            for col_name, col_num in column_mapping.items():
                if col_num and col_name in changes:
                    fill = yellow if changes[col_name] else green
                    ws.cell(row=row, column=col_num).fill = fill
        wb.save(out_path)

        # === LOG FILE ===
        log_path = os.path.join(downloads_folder, f"update_log_{timestamp}.xlsx")
        summary_data = {
            "Info": ["Data/Hora", "Arquivo Calm", "Arquivo Schedule", "Arquivo Salvo",
                     "Total Mapeados", "Total Atualizados", "Total de Alterações"],
            "Valor": [
                datetime.now().strftime('%d/%m/%Y %H:%M:%S'),
                os.path.basename(calm_path),
                os.path.basename(schedule_path),
                os.path.basename(out_path),
                len(inter), len(updated), len(change_log)
            ]
        }

        df_summary = pd.DataFrame(summary_data)
        df_changes = pd.DataFrame(change_log)
        df_errors = pd.DataFrame(error_log) if error_log else pd.DataFrame(columns=["External ID", "Title", "Reason"])

        with pd.ExcelWriter(log_path, engine='openpyxl', mode='w') as writer:
            df_summary.to_excel(writer, sheet_name='Summary', index=False)
            df_changes.to_excel(writer, sheet_name='Changes', index=False)
            df_errors.to_excel(writer, sheet_name='Errors', index=False)

        # === Formatting ===
        wb_log = load_workbook(log_path)
        ws_summary = wb_log['Summary']
        for row in ws_summary.iter_rows(min_row=1, max_row=1):
            for cell in row:
                cell.fill = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")

        if 'Changes' in wb_log.sheetnames:
            ws_changes = wb_log['Changes']
            for row in ws_changes.iter_rows(min_row=1, max_row=1):
                for cell in row:
                    cell.fill = PatternFill(start_color="70AD47", end_color="70AD47", fill_type="solid")

        if 'Errors' in wb_log.sheetnames:
            ws_errors = wb_log['Errors']
            for row in ws_errors.iter_rows(min_row=1, max_row=1):
                for cell in row:
                    cell.fill = PatternFill(start_color="FFC000", end_color="FFC000", fill_type="solid")

        wb_log.save(log_path)

        messagebox.showinfo(
            "Sucesso",
            f"✅ Atualização concluída!\n\nArquivo salvo em:\n{out_path}\n\n"
            f"Mapeados: {len(inter)} | Atualizados: {len(updated)} | Alterações: {len(change_log)}\n\n"
            f"Log detalhado salvo em:\n{log_path}"
        )

    except Exception as e:
        traceback.print_exc()
        messagebox.showerror("Erro", f"Ocorreu um erro:\n{e}")


# === Tkinter UI ===
root = Tk()
root.title("Atualização Cloud ALM")
root.geometry("420x280")
root.resizable(False, False)
Label(root, text="📊 Atualização Cloud ALM", font=("Arial", 14, "bold")).pack(pady=8)
Label(root, text="Selecione os arquivos Calm e Schedule (.XLSX)").pack(pady=4)


def pick_calm():
    global calm_path
    calm_path = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx")])
    if calm_path:
        calm_lbl.config(text=f"Calm: {os.path.basename(calm_path)} ✅")


def pick_sched():
    global schedule_path
    schedule_path = filedialog.askopenfilename(filetypes=[("Excel", "*.xlsx")])
    if schedule_path:
        sched_lbl.config(text=f"Schedule: {os.path.basename(schedule_path)} ✅")



Button(root, text="Selecionar cronograma", command=pick_sched, width=25).pack(pady=5)
sched_lbl = Label(root, text="Cronograma: não selecionado")
sched_lbl.pack()
Button(root, text="Selecionar atividades", command=pick_calm, width=25).pack(pady=5)
calm_lbl = Label(root, text="Atividades: não selecionado")
calm_lbl.pack()
Button(root, text="Gerar planilha de carga", command=update_files, bg="#4CAF50", fg="white", width=25).pack(pady=15)
root.mainloop()