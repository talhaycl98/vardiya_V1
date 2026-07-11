# vardiya_programi.py
import tkinter as tk
from tkinter import ttk, messagebox, filedialog
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
import itertools
import random
import time
import threading
from datetime import datetime

# --- VERİLER VE KURALLAR ---
DAYS = ['Pzt', 'Sal', 'Çar', 'Per', 'Cum', 'Cts', 'Paz']
MM_NAME = "ARZU TAHİROĞLU"
PT_NAME = "AZRA GÜNERİGÖK"
FLEX_NAMES = ["ONUR BOĞAHAN", "İMRAN ÇAĞLAR", "MUHAMMED BUDAK", "EVİN BASILGAN", "TALHAN YÜCEL"]
ALL_NAMES = [MM_NAME] + FLEX_NAMES + [PT_NAME]

SHIFTS = {
    'U': '10:00 - 22:00',
    'S': '10:00 - 18:00',
    'A': '14:00 - 22:00',
    'O': 'İzin',
    'P': '16:30 - 22:00'
}

def get_templates(role, pre_assign):
    templates = []
    
    if role == 'PT':
        for o_day in range(5):
            t = ['P'] * 7
            t[o_day] = 'O'
            if all(pre_assign[i] == '' or pre_assign[i] == t[i] for i in range(7)):
                templates.append(t)
        return templates

    s_count = 3 if role == 'MY' else 2
    a_count = 2 if role == 'MY' else 3

    for o_day in range(5):
        if role == 'MM' and o_day != 1:
            continue
        for u_day in range(5):
            if o_day == u_day: continue
            
            base_shifts = ['S'] * s_count + ['A'] * a_count
            for combo in set(itertools.permutations(base_shifts)):
                t = [''] * 7
                t[o_day] = 'O'
                t[u_day] = 'U'
                idx = 0
                for i in range(7):
                    if t[i] == '':
                        t[i] = combo[idx]
                        idx += 1
                
                if all(pre_assign[i] == '' or pre_assign[i] == t[i] for i in range(7)):
                    templates.append(t)
    return templates

def validate_full_schedule(sched, my_name):
    for d in range(7):
        s = sum(1 for e in ALL_NAMES if sched[e][d] == 'S')
        a = sum(1 for e in ALL_NAMES if sched[e][d] == 'A')
        u = sum(1 for e in ALL_NAMES if sched[e][d] == 'U')
        p = sum(1 for e in ALL_NAMES if sched[e][d] == 'P')
        
        if (s + u) < 2: return False
            
        pt_contrib = 1 if (d < 5 and p > 0) else 0
        if (a + u + pt_contrib) < 3: return False
            
        mm_val = sched[MM_NAME][d]
        my_val = sched[my_name][d]
        
        if mm_val == 'O' and my_val != 'U': return False
        if my_val == 'O' and mm_val != 'U': return False
        if mm_val in ['S', 'A'] and my_val in ['S', 'A'] and mm_val == my_val: return False

    return True

def find_schedule_las_vegas(domains, my_name, timeout=10.0):
    start_time = time.time()
    
    shuffled_domains = {name: list(domains[name]) for name in ALL_NAMES}
    
    for name in ALL_NAMES:
        if not shuffled_domains[name]:
            return None

    while (time.time() - start_time) < timeout:
        candidate = {name: random.choice(shuffled_domains[name]) for name in ALL_NAMES}
        if validate_full_schedule(candidate, my_name):
            return candidate

    return None

def create_excel(schedule, output_path):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Haftalık Vardiya Planı"

    green_fill = PatternFill(start_color="A9D08E", end_color="A9D08E", fill_type="solid")
    red_fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
    header_fill = PatternFill(start_color="D9D9D9", end_color="D9D9D9", fill_type="solid")
    
    font_bold = Font(name="Aptos Narrow", size=11, bold=True)
    font_regular = Font(name="Aptos Narrow", size=11, bold=False)
    align_center = Alignment(horizontal="center", vertical="center")
    align_left = Alignment(horizontal="left", vertical="center")
    
    thin_border = Border(
        left=Side(style='thin', color='BFBFBF'), right=Side(style='thin', color='BFBFBF'),
        top=Side(style='thin', color='BFBFBF'), bottom=Side(style='thin', color='BFBFBF')
    )

    headers = ["PERSONEL", "GÖREV", "Pazartesi", "Salı", "Çarşamba", "Perşembe", "Cuma", "Cumartesi", "Pazar", "Brüt Saat", "Mola", "Net Saat"]
    ws.append(headers)
    for col_idx in range(1, len(headers)+1):
        cell = ws.cell(row=1, column=col_idx)
        cell.fill = header_fill
        cell.font = font_bold
        cell.alignment = align_center
        cell.border = thin_border

    row_num = 2
    for emp in ALL_NAMES:
        days = schedule[emp]
        role_label = "YÖNETİM" if emp in [MM_NAME, "ONUR BOĞAHAN", "İMRAN ÇAĞLAR", "MUHAMMED BUDAK", "EVİN BASILGAN", "TALHAN YÜCEL"] else "SATIŞ DANIŞMANI"
        row_data = [emp, role_label]
        
        for d in days:
            row_data.append(d)
        
        is_pt = (emp == PT_NAME)
        brut = "30:00" if is_pt else "56:00"
        mola = "3:00 AM" if is_pt else "7:00 AM"
        net = "30:00" if is_pt else "45:00"
        
        row_data.extend([brut, mola, net])
        ws.append(row_data)

        for col_idx in range(1, 13):
            cell = ws.cell(row=row_num, column=col_idx)
            cell.font = font_regular
            cell.border = thin_border
            cell.alignment = align_center
            
            if 3 <= col_idx <= 9:
                val = cell.value
                if val == 'O':
                    cell.fill = red_fill
                    cell.value = ""
                else:
                    cell.fill = green_fill
                    cell.value = SHIFTS[val]
                    
        ws.cell(row=row_num, column=1).alignment = align_left
        row_num += 1

    for col in ws.columns:
        ws.column_dimensions[col[0].column_letter].width = 15

    wb.save(output_path)

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("Akıllı Vardiya Otomasyonu v4")
        self.geometry("750x420")
        self.eval('tk::PlaceWindow . center')
        
        top_frame = ttk.Frame(self)
        top_frame.pack(pady=10)
        
        ttk.Label(top_frame, text="Müdür Yardımcısı (MY) Seçin:", font=("Arial", 10, "bold")).pack(side=tk.LEFT, padx=5)
        self.my_var = tk.StringVar(value="ONUR BOĞAHAN")
        ttk.Combobox(top_frame, textvariable=self.my_var, values=FLEX_NAMES, state="readonly", width=20).pack(side=tk.LEFT)

        ttk.Label(self, text="U (Full) vardiyası hem Sabah hem Akşam kotalarını doldurur. Boş yerler otomatik tamamlanır.", foreground="green").pack()

        self.grid_frame = ttk.Frame(self)
        self.grid_frame.pack(pady=10)
        
        ttk.Label(self.grid_frame, text="PERSONEL", font=("Arial", 9, "bold")).grid(row=0, column=0, padx=5, pady=5)
        for i, day in enumerate(DAYS):
            ttk.Label(self.grid_frame, text=day, font=("Arial", 9, "bold")).grid(row=0, column=i+1, padx=5, pady=5)

        self.combos = {}
        for row_idx, name in enumerate(ALL_NAMES, start=1):
            ttk.Label(self.grid_frame, text=name).grid(row=row_idx, column=0, sticky="w", padx=5)
            self.combos[name] = []
            
            options = ['', 'P', 'O'] if name == PT_NAME else ['', 'S', 'A', 'U', 'O']
            
            for col_idx in range(7):
                cb = ttk.Combobox(self.grid_frame, values=options, state="readonly", width=3)
                cb.grid(row=row_idx, column=col_idx+1, padx=2, pady=2)
                if name == MM_NAME and col_idx == 1: 
                    cb.set('O')
                    cb.config(state="disabled")
                else:
                    cb.set('')
                self.combos[name].append(cb)

        self.btn = ttk.Button(self, text="Excel'e Aktar ve Oluştur (Maks. 10 Sn)", command=self.start_generation_thread)
        self.btn.pack(pady=15)

    def start_generation_thread(self):
        self.btn.config(text="Hesaplanıyor... Lütfen Bekleyin", state="disabled")
        
        selected_my = self.my_var.get()
        pre_assignments = {name: [cb.get() for cb in self.combos[name]] for name in ALL_NAMES}
        
        domains = {}
        for name in ALL_NAMES:
            role = 'PT' if name == PT_NAME else ('MM' if name == MM_NAME else ('MY' if name == selected_my else 'FLEX'))
            domains[name] = get_templates(role, pre_assignments[name])
            
            if not domains[name]:
                messagebox.showerror("Hata", f"{name} için elle girdiğiniz kısıtlamalar kurallarla çelişiyor!")
                self.btn.config(text="Excel'e Aktar ve Oluştur (Maks. 10 Sn)", state="normal")
                return
                
        threading.Thread(target=self.run_search, args=(domains, selected_my), daemon=True).start()

    def run_search(self, domains, selected_my):
        schedule = find_schedule_las_vegas(domains, selected_my, timeout=10.0)
        self.after(0, self.finish_generation, schedule)

    def finish_generation(self, schedule):
        if schedule:
            now_str = datetime.now().strftime("%m%d_%H%M")
            default_filename = f"Vardiya_Plani_{now_str}.xlsx"
            
            save_path = filedialog.asksaveasfilename(
                defaultextension=".xlsx", initialfile=default_filename,
                title="Excel Dosyasını Kaydet", filetypes=[("Excel Dosyaları", "*.xlsx")]
            )
            
            if save_path:
                try:
                    create_excel(schedule, save_path)
                    messagebox.showinfo("Başarılı", "Vardiya planı başarıyla oluşturuldu!")
                except Exception as e:
                    messagebox.showerror("Hata", f"Dosya kaydedilirken hata oluştu:\n{str(e)}")
        else:
            messagebox.showwarning("Çözüm Bulunamadı", "10 saniye boyunca denendi ancak çözüm bulunamadı. Lütfen kısıtlamaları azaltıp tekrar deneyin.")
            
        self.btn.config(text="Excel'e Aktar ve Oluştur (Maks. 10 Sn)", state="normal")

if __name__ == "__main__":
    app = App()
    app.mainloop()