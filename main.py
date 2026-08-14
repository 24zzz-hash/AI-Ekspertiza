import sys, math, itertools, os, time, threading, traceback
import customtkinter as ctk
from tkinter import filedialog, messagebox

try:
    import ifcopenshell, ifcopenshell.util.placement, ifcopenshell.util.element
    import openpyxl
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    messagebox.showerror("Xato", "Kutubxonalar yetishmayapti!\nIltimos 'pip install ifcopenshell openpyxl customtkinter' ni ishlating.")
    sys.exit(1)

# === SEMANTIK LUG'AT ===
ROOM_NORMS = {
    "o'quv": 2.5, "аудитор": 2.5, "sinf": 2.5, "ma'ruza": 2.5,
    "laborator": 5.5, "лаборатор": 5.5,
    "zal": 1.8, "зал": 1.8, "majlis": 1.8,
    "kafedra": 6.0, "dekanat": 6.0, "xona": 6.0, "кабинет": 6.0
}
DEFAULT_NORM = 3.0 

def get_coords(el):
    try:
        matrix = ifcopenshell.util.placement.get_local_placement(el.ObjectPlacement)
        return (matrix[0, 3], matrix[1, 3]) 
    except: return None

def get_door_width(door):
    if hasattr(door, "OverallWidth") and door.OverallWidth: return float(door.OverallWidth)
    psets = ifcopenshell.util.element.get_psets(door)
    if psets:
        for pset_data in psets.values():
            for k, v in pset_data.items():
                if any(x in k.lower() for x in ["width", "ширина"]):
                    try: return float(v)
                    except: continue
    return 900.0 

def get_space_prop(space, keys):
    psets = ifcopenshell.util.element.get_psets(space)
    if not psets: return None
    for pset_data in psets.values():
        for k, v in pset_data.items():
            if any(word in k.lower() for word in keys):
                try: return float(v)
                except: continue 
    return None

def get_semantic_norm(name):
    name_lower = name.lower()
    for key, norm in ROOM_NORMS.items():
        if key in name_lower: return norm, key
    return DEFAULT_NORM, "standart"

def calculate_distance(p1, p2):
    return math.sqrt((p2[0] - p1[0])**2 + (p2[1] - p1[1])**2)

def get_door_swing(door, space):
    try:
        d_mat = ifcopenshell.util.placement.get_local_placement(door.ObjectPlacement)
        d_x, d_y = d_mat[0, 3], d_mat[1, 3]
        d_y_vec = (d_mat[0, 1], d_mat[1, 1]) 
        
        s_mat = ifcopenshell.util.placement.get_local_placement(space.ObjectPlacement)
        s_x, s_y = s_mat[0, 3], s_mat[1, 3]
        
        v_x, v_y = d_x - s_x, d_y - s_y
        length = math.sqrt(v_x**2 + v_y**2)
        if length == 0: return "NOMA'LUM"
        
        dot_product = (v_x / length) * d_y_vec[0] + (v_y / length) * d_y_vec[1]
        return "TASHQARIGA" if dot_product > 0 else "ICHKARIGA"
    except:
        return "NOMA'LUM"

def extract_project_passport(ifc_file):
    data = {
        "Tashkilot nomi (Название организации)": "Kiritilmagan",
        "Loyiha nomi (Наименование проекта)": "Kiritilmagan",
        "Bino nomi (Наименование здания)": "Kiritilmagan",
        "Loyiha manzili (Адрес проекта)": "Kiritilmagan",
        "Buyurtmachi (Заказчик)": "Kiritilmagan",
        "Loyihachi (Разработал)": "Kiritilmagan",
        "Loyiha bosqichi (Статус проекта)": "Kiritilmagan"
    }
    try:
        projects = ifc_file.by_type("IfcProject")
        buildings = ifc_file.by_type("IfcBuilding")
        sites = ifc_file.by_type("IfcSite") 

        raw_authors = []
        raw_orgs = []
        raw_clients = []

        author_keys = ["author", "разработал", "автор", "designer", "architect", "архитектор", "loyihachi", "tekshirdi", "tasdiqladi", "гип", "gip", "gap", "гап", "проверил", "bajar"]

        if projects:
            p = projects[0]
            data["Loyiha nomi (Наименование проекта)"] = getattr(p, "LongName", None) or getattr(p, "Name", "Kiritilmagan")
            data["Loyiha bosqichi (Статус проекта)"] = getattr(p, "Phase", "Kiritilmagan")
            
            if hasattr(p, "OwnerHistory") and p.OwnerHistory and p.OwnerHistory.OwningUser:
                user = p.OwnerHistory.OwningUser
                if hasattr(user, "TheOrganization") and user.TheOrganization:
                    org_name = getattr(user.TheOrganization, "Name", "")
                    if org_name and org_name.lower() not in ["none", "null"]:
                        raw_orgs.append(org_name)

        for entity in (list(projects) + list(buildings) + list(sites)):
            if entity.is_a("IfcBuilding"):
                b_name = getattr(entity, "LongName", None) or getattr(entity, "Name", None)
                if b_name and data["Bino nomi (Наименование здания)"] == "Kiritilmagan":
                    data["Bino nomi (Наименование здания)"] = b_name

                if hasattr(entity, "BuildingAddress") and entity.BuildingAddress:
                    addr = entity.BuildingAddress
                    parts = []
                    if getattr(addr, "Town", None): parts.append(addr.Town)
                    if getattr(addr, "Region", None): parts.append(addr.Region)
                    if getattr(addr, "AddressLines", None):
                        for line in addr.AddressLines: parts.append(line)
                    if parts: data["Loyiha manzili (Адрес проекта)"] = ", ".join(parts)

            psets = ifcopenshell.util.element.get_psets(entity)
            if psets:
                for _, p_dict in psets.items():
                    for k, v in p_dict.items():
                        if not v: continue
                        kl = k.lower()
                        val_str = str(v).strip()
                        if val_str.lower() in ["none", "null", ""]: continue
                        
                        if any(x in kl for x in ["client", "заказчик", "buyurtmachi", "customer"]): raw_clients.append(val_str)
                        if any(x in kl for x in ["organization", "организация", "tashkilot", "company"]): raw_orgs.append(val_str)
                        if any(x in kl for x in ["address", "адрес", "manzil"]): data["Loyiha manzili (Адрес проекта)"] = val_str
                        if any(x in kl for x in author_keys): raw_authors.append(val_str)

        def smart_dedup(raw_list):
            cleaned = []
            for item in raw_list:
                parts = [p.strip() for p in str(item).replace(';', ',').split(',')]
                for p in parts:
                    if p and p.lower() not in [c.lower() for c in cleaned]:
                        cleaned.append(p)
            return ", ".join(cleaned)

        if raw_authors: data["Loyihachi (Разработал)"] = smart_dedup(raw_authors)
        if raw_orgs: data["Tashkilot nomi (Название организации)"] = smart_dedup(raw_orgs)
        if raw_clients: data["Buyurtmachi (Заказчик)"] = smart_dedup(raw_clients)

    except Exception as e:
        print(f"Pasport xatosi: {e}")
        
    return data

# =========================================================================
# === GRAPHICAL USER INTERFACE (GUI) ======================================
# =========================================================================

ctk.set_appearance_mode("Light") 
ctk.set_default_color_theme("blue")

class BIMApp(ctk.CTk):
    def __init__(self):
        super().__init__()
        
        # YANGI NOMI
        self.title("EvacBIM Auditor (AI modul)")
        self.geometry("1100x750")
        self.file_path = ""
        
        self.grid_columnconfigure(0, weight=1)
        self.grid_rowconfigure(2, weight=1) 
        self.grid_rowconfigure(3, weight=0) 
        self.grid_rowconfigure(4, weight=0) 

        title_text = "ShNQ 2.01.02-04: Binolar va inshootlarning yong'in xavfsizligi.\nEvakuatsiya yo'llarining kompleks BIM-auditi"
        self.header = ctk.CTkLabel(self, text=title_text, font=ctk.CTkFont(size=18, weight="bold"), justify="center")
        self.header.grid(row=0, column=0, padx=20, pady=(20, 10))

        self.control_frame = ctk.CTkFrame(self)
        self.control_frame.grid(row=1, column=0, padx=20, pady=10, sticky="ew")
        self.control_frame.grid_columnconfigure(1, weight=1)

        self.btn_select = ctk.CTkButton(self.control_frame, text="IFC Faylni Tanlash", command=self.select_file, width=150)
        self.btn_select.grid(row=0, column=0, padx=10, pady=10)

        self.lbl_file = ctk.CTkLabel(self.control_frame, text="Fayl tanlanmagan", text_color="gray")
        self.lbl_file.grid(row=0, column=1, padx=10, pady=10, sticky="w")

        self.btn_run = ctk.CTkButton(self.control_frame, text="Tahlilni Boshlash", command=self.run_analysis_thread, width=150, fg_color="#28a745", hover_color="#218838", state="disabled")
        self.btn_run.grid(row=0, column=2, padx=10, pady=10)

        self.console = ctk.CTkTextbox(self, font=ctk.CTkFont(family="Consolas", size=13), wrap="none")
        self.console.grid(row=2, column=0, padx=20, pady=10, sticky="nsew")
        
        self.console.tag_config("RED", foreground="#D32F2F")     
        self.console.tag_config("GREEN", foreground="#2E7D32")   
        self.console.tag_config("YELLOW", foreground="#F57F17")  
        self.console.tag_config("CYAN", foreground="#1976D2")    
        self.console.tag_config("GRAY", foreground="#757575")    

        self.progress = ctk.CTkProgressBar(self, mode="indeterminate")
        self.progress.grid(row=3, column=0, padx=20, pady=(0, 10), sticky="ew")
        self.progress.set(0)

        self.footer_frame = ctk.CTkFrame(self, fg_color="transparent")
        self.footer_frame.grid(row=4, column=0, padx=20, pady=(0, 15), sticky="ew")
        
        credits_text = "Authors: Zafar Matniyazov / Zilola Rakhmatillaeva / Samidullo Elmurodov / Nizomiddin Buronov / Tajibayev Jurat\n" \
                       "Developed at the Tashkent University of Architecture and Civil Engineering"
        self.lbl_credits = ctk.CTkLabel(self.footer_frame, text=credits_text, font=ctk.CTkFont(size=12, slant="italic"), text_color="gray")
        self.lbl_credits.pack(side="bottom")

    def log(self, text, color_tag=None):
        if color_tag: self.console.insert("end", text + "\n", color_tag)
        else: self.console.insert("end", text + "\n")
        self.console.see("end")

    def log_colored(self, parts):
        for text, tag in parts:
            if tag: self.console.insert("end", text, tag)
            else: self.console.insert("end", text)
        self.console.insert("end", "\n")
        self.console.see("end")

    def select_file(self):
        filetypes = (("IFC files", "*.ifc"), ("All files", "*.*"))
        self.file_path = filedialog.askopenfilename(title="IFC modelni tanlang", filetypes=filetypes)
        if self.file_path:
            self.lbl_file.configure(text=os.path.basename(self.file_path), text_color="black")
            self.btn_run.configure(state="normal")
            self.log(f"[TAYYOR] Fayl tanlandi: {self.file_path}", "GREEN")

    def run_analysis_thread(self):
        self.btn_run.configure(state="disabled")
        self.btn_select.configure(state="disabled")
        self.progress.start()
        self.console.delete("1.0", "end")
        self.log("Tahlil boshlanmoqda... Iltimos, kuting.", "CYAN")
        threading.Thread(target=self.run_edc_check_safely, args=(self.file_path,)).start()

    def run_edc_check_safely(self, file_path):
        try:
            self.run_edc_check(file_path)
        except Exception as e:
            error_trace = traceback.format_exc()
            self.log(f"\n[KUTILMAGAN XATO] Dastur ishlashida xatolik yuz berdi:\n{error_trace}", "RED")
        finally:
            self.finish_analysis()

    def run_edc_check(self, file_path):
        start_time = time.time()
        ifc_file = ifcopenshell.open(file_path)

        passport_data = extract_project_passport(ifc_file)
        self.log("\n===========================================================", "CYAN")
        self.log("LOYIHA PASPORTI (IFC MA'LUMOTLARI):", "CYAN")
        for k, v in passport_data.items():
            self.log(f" > {k.split(' (')[0]}: {v}")
        self.log("===========================================================\n", "CYAN")

        all_doors_raw = ifc_file.by_type("IfcDoor")
        door_exclude_words = ["проем", "проём", "proyom", "pro'yom", "opening", "qirqim"]
        
        total_physical_doors = 0
        for d in all_doors_raw:
            d_name = (d.Name or "").lower()
            door_type_obj = ifcopenshell.util.element.get_type(d)
            d_type = (door_type_obj.Name or "").lower() if door_type_obj else ""
            if not any(w in d_name or w in d_type for w in door_exclude_words):
                total_physical_doors += 1

        analyzed_doors_set = set() 
        all_spaces = ifc_file.by_type("IfcSpace")
        excluded_words = [
            "коридор", "corridor", "koridor", "yo'lak", "холл", "hall", "xoll", "holl", 
            "zina", "stair", "lift", "shlyuz", 
            "санузел", "туалет", "hojat", "xojat", "sanuzel", "wc", "washroom", "ванн"
        ]
        
        door_to_spaces = {}
        for boundary in ifc_file.by_type("IfcRelSpaceBoundary"):
            door = boundary.RelatedBuildingElement
            space = boundary.RelatingSpace
            if door and door.is_a("IfcDoor") and space and space.is_a("IfcSpace"):
                d_id = door.GlobalId
                if d_id not in door_to_spaces: door_to_spaces[d_id] = set()
                door_to_spaces[d_id].add(space)

        dist_data, width_data, econ_data, swing_data = [], [], [], []
        stats = {'total': 0, 'bad_dist': 0, 'bad_width': 0, 'bad_econ': 0, 'bad_swing': 0}

        self.log("-" * 125, "CYAN")
        self.log(f"{'Xona / ID':<15} | {'Masofa (5.15-b)':<30} | {'Kenglik (5.27-b)':<20} | {'Ochilish (5.17-b)':<20} | {'Iqtisodiyot (5D)'}", "CYAN")
        self.log("-" * 125, "CYAN")

        for space in all_spaces:
            name = (space.Name or "").lower()
            long_name = (getattr(space, "LongName", "") or "").lower()
            if any(w in name or w in long_name for w in excluded_words): continue

            raw_doors = []
            for boundary in getattr(space, "BoundedBy", []):
                if boundary.is_a("IfcRelSpaceBoundary") and boundary.RelatedBuildingElement:
                    door = boundary.RelatedBuildingElement
                    if door and door.is_a("IfcDoor"):
                        connected = door_to_spaces.get(door.GlobalId, set())
                        is_exit = len(connected) <= 1
                        if not is_exit:
                            for c_space in connected:
                                c_n, c_l = (c_space.Name or "").lower(), (getattr(c_space, "LongName", "") or "").lower()
                                if any(w in c_n or w in c_l for w in excluded_words): is_exit = True; break
                        if is_exit: 
                            d_coords = get_coords(door)
                            raw_doors.append({'obj': door, 'coords': d_coords, 'width': get_door_width(door)/1000.0, 'id': door.GlobalId})
            
            unique_exits = []
            for d in raw_doors:
                if d['coords']: 
                    unique_exits.append(d)
                    analyzed_doors_set.add(d['id']) 

            if len(unique_exits) == 0: continue
            stats['total'] += 1

            Area_raw = get_space_prop(space, ["area", "площадь", "maydon"])
            Area = (Area_raw / 1000000.0 if Area_raw > 10000.0 else float(Area_raw)) if Area_raw else 50.0 
            norm_val, norm_name = get_semantic_norm(name + " " + long_name)
            people_count = math.ceil(Area / norm_val)
            req_width = 1.2 * len(unique_exits) if people_count >= 50 else 0.8 * len(unique_exits)
            actual_width = sum(d['width'] for d in unique_exits)
            req_width_per_door = 1.2 if people_count >= 50 else 0.8 

            status_dist, status_width = "taalluqli emas", "ME'YORGA MOS"
            room_s_swing, room_s_econ = "taalluqli emas", "ME'YORDA"

            if actual_width < req_width:
                status_width = "CHETLANISH"
                stats['bad_width'] += 1
            tavsiya_w = f"Kamida {req_width - actual_width:.2f} m kengaytirish" if status_width == "CHETLANISH" else "Me'yorda"
            width_data.append([space.Name, round(Area, 2), f"{norm_val} ({norm_name})", people_count, round(actual_width, 2), round(req_width, 2), status_width, tavsiya_w])

            if len(unique_exits) >= 2:
                P_raw = get_space_prop(space, ["perimeter", "периметр"])
                P = (P_raw / 1000.0) if P_raw else 1.0
                
                if people_count < 50:
                    status_dist = "taalluqli emas"
                    tavsiya_d = f"Odam < 50 ({people_count} kishi). 2-eshik ixtiyoriy."
                    dist_data.append([space.Name, len(unique_exits), round(P, 2), "-", "-", status_dist, tavsiya_d])
                else:
                    max_dist = max([calculate_distance(pair[0]['coords'], pair[1]['coords']) / 1000.0 - (pair[0]['width']/2.0) - (pair[1]['width']/2.0) for pair in itertools.combinations(unique_exits, 2)])
                    L_req = math.sqrt(P * (len(unique_exits) - 1))
                    if max_dist < L_req:
                        status_dist = "CHETLANISH"
                        stats['bad_dist'] += 1
                    else:
                        status_dist = "ME'YORGA MOS"
                    tavsiya_d = f"Kamida {L_req - max_dist:.2f} m uzoqlashtirish" if status_dist == "CHETLANISH" else "Me'yorda"
                    dist_data.append([space.Name, len(unique_exits), round(P, 2), round(max_dist, 2), round(L_req, 2), status_dist, tavsiya_d])

            for d in unique_exits:
                w = d['width']
                if w >= 1.2 and req_width_per_door <= 0.9:
                    s_econ = "ORTIQCHA XARAJAT"
                    t_econ = f"0.9 m yetarli (Hozirgi: {w:.2f} m)"
                    stats['bad_econ'] += 1
                    room_s_econ = "ORTIQCHA XARAJAT"
                else:
                    s_econ, t_econ = "ME'YORDA", "Maqbul tanlov"
                econ_data.append([space.Name, d['id'], round(w, 2), round(req_width_per_door, 2), s_econ, t_econ])

                swing_dir = get_door_swing(d['obj'], space)
                if people_count > 15:
                    if swing_dir == "ICHKARIGA":
                        s_swing = "GUMON (TEKSHIRING)"
                        t_swing = "Odam > 15. IFC 'ICHKARIGA' ko'rsatmoqda."
                        stats['bad_swing'] += 1
                        room_s_swing = "GUMON"
                    elif swing_dir == "TASHQARIGA":
                        s_swing = "ME'YORGA MOS"
                        t_swing = "To'g'ri (Tashqariga)"
                        if room_s_swing != "GUMON": room_s_swing = "ME'YORGA MOS"
                    else:
                        s_swing = "TEKSHIRING"
                        t_swing = "IFC da vektor topilmadi."
                        if room_s_swing not in ["GUMON", "ME'YORGA MOS"]: room_s_swing = "TEKSHIRING"
                else:
                    s_swing = "taalluqli emas"
                    t_swing = f"Odam < 15 ({people_count} kishi)."
                    
                swing_data.append([space.Name, d['id'], people_count, swing_dir, s_swing, t_swing])

            col_d = "GREEN" if status_dist == "ME'YORGA MOS" else ("GRAY" if status_dist == "taalluqli emas" else "RED")
            col_w = "GREEN" if status_width == "ME'YORGA MOS" else "RED"
            col_s = "YELLOW" if room_s_swing == "GUMON" else ("GRAY" if room_s_swing == "taalluqli emas" else "GREEN")
            col_e = "YELLOW" if room_s_econ == "ORTIQCHA XARAJAT" else "GREEN"

            parts = [
                (f"{space.Name[:15]:<15} | ", None),
                (f"{status_dist[:30]:<30}", col_d),
                (" | ", None),
                (f"{status_width[:20]:<20}", col_w),
                (" | ", None),
                (f"{room_s_swing[:20]:<20}", col_s),
                (" | ", None),
                (f"{room_s_econ}", col_e)
            ]
            self.log_colored(parts)

        elapsed_time = time.time() - start_time
        analyzed_doors_count = len(analyzed_doors_set)

        summary = [
            f"BIM-modeldagi jami eshiklar (Proyomlar olib tashlandi): {total_physical_doors} ta",
            f"Auditda qatnashgan maqsadli eshiklar (Tranzit va sanuzellarsiz): {analyzed_doors_count} ta",
            "-" * 60,
            f"Jami tekshirilgan xonalar: {stats['total']} ta",
            f"Masofa bo'yicha chetlanishlar (5.15-band): {stats['bad_dist']} ta",
            f"Kenglik bo'yicha chetlanishlar (5.27-band): {stats['bad_width']} ta",
            f"Iqtisodiy ortiqcha xarajat topildi (BIM 5D): {stats['bad_econ']} ta",
            f"Ochilish vektori shubhali eshiklar (5.17-band): {stats['bad_swing']} ta",
            f"Tahlil vaqti: {elapsed_time:.2f} soniya"
        ]
        
        self.log("-" * 125, "CYAN")
        self.log("\n--- YAKUNIY HISOBOT ---", "GREEN")
        for line in summary: self.log(line)
        
        if dist_data or width_data or econ_data or swing_data:
            self.save_to_excel(passport_data, dist_data, width_data, econ_data, swing_data, file_path, summary)

    def save_to_excel(self, passport_data, dist_data, width_data, econ_data, swing_data, original_file_path, summary_lines):
        excel_path = f"{os.path.splitext(original_file_path)[0]}_Hisobot.xlsx"
        try:
            wb = openpyxl.Workbook()
            red_fill = PatternFill(start_color="FFCCCC", end_color="FFCCCC", fill_type="solid")
            yellow_fill = PatternFill(start_color="FFF2CC", end_color="FFF2CC", fill_type="solid")
            header_fill = PatternFill(start_color="D9E1F2", end_color="D9E1F2", fill_type="solid") 
            thin_border = Border(left=Side(style='thin'), right=Side(style='thin'), top=Side(style='thin'), bottom=Side(style='thin'))
            center_align = Alignment(horizontal="center", vertical="center", wrap_text=True)
            left_align = Alignment(horizontal="left", vertical="center", wrap_text=True)
            
            ws_pass = wb.active
            ws_pass.title = "Loyiha Pasporti"
            ws_pass.merge_cells('A1:B1')
            ws_pass['A1'] = "LOYIHA PASPORTI / ПАСПОРТ ПРОЕКТА"
            ws_pass['A1'].font = Font(bold=True, size=14)
            ws_pass['A1'].alignment = center_align
            ws_pass['A1'].fill = header_fill
            ws_pass['A1'].border = thin_border
            ws_pass.cell(row=1, column=2).border = thin_border

            row_idx = 2
            for key, value in passport_data.items():
                ws_pass.cell(row=row_idx, column=1, value=key).font = Font(bold=True)
                ws_pass.cell(row=row_idx, column=1).alignment = left_align
                ws_pass.cell(row=row_idx, column=1).border = thin_border
                
                ws_pass.cell(row=row_idx, column=2, value=value).font = Font(bold=False)
                ws_pass.cell(row=row_idx, column=2).alignment = left_align
                ws_pass.cell(row=row_idx, column=2).border = thin_border
                row_idx += 1
                
            ws_pass.column_dimensions['A'].width = 45
            ws_pass.column_dimensions['B'].width = 55

            ws1 = wb.create_sheet(title="Tarqoqlik (Masofa)")
            ws1.merge_cells('A1:G1'); ws1['A1'] = "ShNQ 2.01.02-04 (5.15-band): Evakuatsiya chiqishlari tarqoqligi."
            ws1.append(['Xona', 'Chiqishlar', 'Perimetr (m)', 'L_fakt (m)', 'L_talab (m)', 'Holat', 'Tavsiya'])
            for r_idx, r_data in enumerate(dist_data, start=3):
                ws1.append(r_data)
                if r_data[5] == "CHETLANISH": ws1.cell(row=r_idx, column=1).fill = red_fill

            ws2 = wb.create_sheet(title="O'tkazuvchanlik")
            ws2.merge_cells('A1:H1'); ws2['A1'] = "ShNQ 2.01.02-04 (5.27-band): Eshiklar kengligi."
            ws2.append(['Xona', 'Maydon (m2)', "Me'yor (m2)", 'Odamlar', 'Faktik Kenglik', 'Talab Kenglik', 'Holat', 'Tavsiya'])
            for r_idx, r_data in enumerate(width_data, start=3):
                ws2.append(r_data)
                if r_data[6] == "CHETLANISH": ws2.cell(row=r_idx, column=1).fill = red_fill

            ws3 = wb.create_sheet(title="Iqtisodiy tahlil")
            ws3.merge_cells('A1:F1'); ws3['A1'] = "BIM 5D: Ortiqcha xarajatlar tahlili."
            ws3.append(['Xona', 'ID Eshik', 'Haqiqiy kengligi (m)', "Talab qilingan (m)", 'Holat', 'Tavsiya'])
            for r_idx, r_data in enumerate(econ_data, start=3):
                ws3.append(r_data)
                if r_data[4] == "ORTIQCHA XARAJAT": ws3.cell(row=r_idx, column=1).fill = yellow_fill

            ws4 = wb.create_sheet(title="Ochilish yo'nalishi")
            ws4.merge_cells('A1:F1'); ws4['A1'] = "ShNQ 2.01.02-04 (5.17-band): Ochilish yo'nalishi."
            ws4.append(['Xona', 'ID Eshik', 'Odamlar soni', 'Ochilish vektori', 'Holat', 'Tavsiya'])
            for r_idx, r_data in enumerate(swing_data, start=3):
                ws4.append(r_data)
                if "GUMON" in str(r_data[4]): ws4.cell(row=r_idx, column=1).fill = yellow_fill

            ws5 = wb.create_sheet(title="Statistika")
            for line in summary_lines: ws5.append([line])

            green_font = Font(color="15803d", bold=True)
            red_font = Font(color="9C0000", bold=True)
            yellow_font = Font(color="B8860B", bold=True)
            gray_font = Font(color="666666", italic=True)
            black_font = Font(color="000000", bold=False)

            for sheet in [ws1, ws2, ws3, ws4]:
                sheet['A1'].font = Font(bold=True, size=11); sheet.row_dimensions[1].height = 25; sheet['A1'].alignment = center_align
                for cell in sheet[2]: cell.fill = header_fill; cell.font = Font(bold=True); cell.border = thin_border; cell.alignment = center_align
                
                for col_idx in range(1, sheet.max_column + 1):
                    col_letter = get_column_letter(col_idx)
                    col_header = str(sheet.cell(row=2, column=col_idx).value)
                    max_length = 0
                    
                    for row_idx in range(2, sheet.max_row + 1):
                        cell = sheet.cell(row=row_idx, column=col_idx)
                        if cell.value is not None: 
                            cell.border = thin_border
                            cell.alignment = center_align
                            val_str = str(cell.value)
                            max_length = max(max_length, len(val_str))
                            
                            if row_idx > 2:
                                if col_header == "Holat":
                                    if val_str in ["ME'YORGA MOS", "ME'YORDA"]:
                                        cell.font = green_font
                                    elif val_str == "CHETLANISH":
                                        cell.font = red_font
                                    elif val_str == "ORTIQCHA XARAJAT" or "GUMON" in val_str or "TEKSHIRING" in val_str:
                                        cell.font = yellow_font
                                    elif "taalluqli emas" in val_str.lower():
                                        cell.font = gray_font
                                elif col_header == "Tavsiya":
                                    cell.font = black_font 

                    sheet.column_dimensions[col_letter].width = min(max(max_length + 3, 12), 65)

            ws5.column_dimensions['A'].width = 85
            for row_idx in range(1, ws5.max_row + 1):
                ws5.cell(row=row_idx, column=1).font = Font(bold=True, size=11)

            wb.save(excel_path)
            self.log(f"\n[MUVAFFAQIYATLI] Excel hisobot saqlandi:\n{excel_path}", "GREEN")
            os.startfile(excel_path)
            
        except PermissionError:
            self.log("\n[XATO] Excel fayli ochiq! Iltimos uni yopib, tahlilni qayta ishga tushiring.", "RED")

    def finish_analysis(self):
        self.progress.stop()
        self.btn_run.configure(state="normal")
        self.btn_select.configure(state="normal")

if __name__ == "__main__":
    app = BIMApp()
    app.mainloop()