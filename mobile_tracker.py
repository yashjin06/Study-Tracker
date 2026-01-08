import flet as ft
import json

# === DEFAULT CONFIGURATION ===
DEFAULT_CONFIG = [
    {"Group Name": "Group 1", "Subject Name": "Financial Reporting (FR)", "Sheet ID": "FR_Log"},
    {"Group Name": "Group 1", "Subject Name": "Adv. Financial Mgmt (AFM)", "Sheet ID": "AFM_Log"},
    {"Group Name": "Group 1", "Subject Name": "Adv. Auditing (Audit)", "Sheet ID": "Audit_Log"},
    {"Group Name": "Group 2", "Subject Name": "Direct Tax (DT)", "Sheet ID": "DT_Log"},
    {"Group Name": "Group 2", "Subject Name": "Indirect Tax (IDT)", "Sheet ID": "IDT_Log"},
    {"Group Name": "Group 2", "Subject Name": "Integrated Business (IBS)", "Sheet ID": "IBS_Log"},
]

# === DATA HANDLER ===
class DataHandler:
    def __init__(self, page: ft.Page):
        self.page = page
        self.init_storage()

    def init_storage(self):
        if not self.page.client_storage.contains_key("sys_config"):
            self.page.client_storage.set("sys_config", DEFAULT_CONFIG)
        if not self.page.client_storage.contains_key("user_details"):
            self.page.client_storage.set("user_details", {"name": "", "reg_no": ""})

    def get_config(self):
        return self.page.client_storage.get("sys_config")

    def get_subject_data(self, sheet_id):
        if self.page.client_storage.contains_key(sheet_id):
            return self.page.client_storage.get(sheet_id)
        return []

    def save_subject_data(self, sheet_id, data):
        self.page.client_storage.set(sheet_id, data)
        
    def get_user_details(self):
        return self.page.client_storage.get("user_details")
        
    def save_user_details(self, name, reg_no):
        self.page.client_storage.set("user_details", {"name": name, "reg_no": reg_no})

    def calculate_stats(self):
        config = self.get_config()
        group_progress = {} 
        for row in config:
            grp = row["Group Name"]
            sid = row["Sheet ID"]
            data = self.get_subject_data(sid)
            if not data:
                subj_prog = 0
            else:
                total_p = sum([float(r.get("pct", 0)) for r in data])
                subj_prog = total_p / len(data) if len(data) > 0 else 0
            
            if grp not in group_progress: group_progress[grp] = []
            group_progress[grp].append(subj_prog)
            
        final_stats = []
        for g, progs in group_progress.items():
            avg = sum(progs) / len(progs) if progs else 0
            final_stats.append({"name": g, "value": avg})
        return final_stats

# === VIEWS (Functional) ===

def DashboardView(dh):
    # User Details
    u_det = dh.get_user_details()
    
    def save_details(e):
        dh.save_user_details(name_field.value, reg_field.value)

    name_field = ft.TextField(label="Name", value=u_det["name"], on_change=save_details, expand=True)
    reg_field = ft.TextField(label="Reg No", value=u_det["reg_no"], on_change=save_details, expand=True)
    
    # Stats
    stats = dh.calculate_stats()
    stat_cards = []
    for s in stats:
        prog_val = s['value'] / 100
        stat_cards.append(
            ft.Card(
                content=ft.Container(
                    content=ft.Column([
                        ft.Text(s['name'], weight=ft.FontWeight.BOLD, size=16),
                        ft.ProgressBar(value=prog_val, color=ft.colors.TEAL, bgcolor=ft.colors.GREY_800),
                        ft.Text(f"{s['value']:.1f}% Completed", size=12, color=ft.colors.GREY_400)
                    ], spacing=10),
                    padding=15
                )
            )
        )

    return ft.Column([
        ft.Text("STUDY DASHBOARD", size=20, weight=ft.FontWeight.BOLD, color=ft.colors.TEAL),
        ft.Row([name_field, reg_field]),
        ft.Divider(),
        ft.Text("Overall Progress", size=14, color=ft.colors.GREY_300),
        ft.Column(stat_cards, spacing=10)
    ], scroll=ft.ScrollMode.AUTO)

def SubjectListView(dh, on_subject_click):
    config = dh.get_config()
    groups = {}
    for r in config:
        g = r["Group Name"]
        if g not in groups: groups[g] = []
        groups[g].append(r)

    ui_groups = []
    for g_name, items in groups.items():
        tiles = []
        for item in items:
            sid = item["Sheet ID"]
            sname = item["Subject Name"]
            # Capture sid in closure
            tiles.append(
                ft.ListTile(
                    leading=ft.Icon(ft.icons.BOOK, color=ft.colors.TEAL),
                    title=ft.Text(sname),
                    on_click=lambda e, s=sid: on_subject_click(s)
                )
            )
        
        ui_groups.append(
            ft.ExpansionTile(
                title=ft.Text(g_name, weight=ft.FontWeight.BOLD),
                initially_expanded=True,
                controls=tiles,
                text_color=ft.colors.TEAL
            )
        )

    return ft.ListView(controls=ui_groups, expand=1)

def SubjectDetailView(dh, sheet_id, on_back):
    data = dh.get_subject_data(sheet_id)
    if not data:
        data = [
            {"idx": 1, "chapter": "Introduction", "dur": 2.5, "pct": 0, "done": False},
            {"idx": 2, "chapter": "Concepts", "dur": 3.0, "pct": 0, "done": False},
            {"idx": 3, "chapter": "Advanced Topic", "dur": 4.0, "pct": 0, "done": False},
        ]
        dh.save_subject_data(sheet_id, data)

    dt = ft.DataTable(
        columns=[
            ft.DataColumn(ft.Text("#", width=30)),
            ft.DataColumn(ft.Text("Chapter", width=150)),
            ft.DataColumn(ft.Text("Prog", width=50)),
            ft.DataColumn(ft.Text("Done", width=50)),
        ],
        rows=[],
        border=ft.border.all(1, ft.colors.GREY_800),
        vertical_lines=ft.border.all(1, ft.colors.GREY_800),
        horizontal_lines=ft.border.all(1, ft.colors.GREY_800),
    )

    def save():
        dh.save_subject_data(sheet_id, data)
        load_rows() # Refresh UI if needed

    def update_prog(idx, val):
        try:
            v = float(val)
            if v > 100: v = 100
            data[idx]["pct"] = v
            if v == 100: data[idx]["done"] = True
            elif v < 100: data[idx]["done"] = False
            save()
        except:
            pass

    def update_done(idx, val):
        data[idx]["done"] = val
        data[idx]["pct"] = 100 if val else 0
        save()

    def load_rows():
        dt.rows = []
        for i, row in enumerate(data):
            dt.rows.append(
                ft.DataRow(
                    cells=[
                        ft.DataCell(ft.Text(str(row["idx"]))),
                        ft.DataCell(ft.Text(row["chapter"])),
                        ft.DataCell(
                            ft.TextField(
                                value=str(row["pct"]), width=60, text_size=12,
                                on_submit=lambda e, index=i: update_prog(index, e.control.value)
                            )
                        ),
                        ft.DataCell(
                            ft.Checkbox(
                                value=row["done"],
                                on_change=lambda e, index=i: update_done(index, e.control.value)
                            )
                        ),
                    ]
                )
            )
        dt.update()

    load_rows()

    return ft.Column([
        ft.Row([
            ft.IconButton(ft.icons.ARROW_BACK, on_click=on_back),
            ft.Text(f"Subject: {sheet_id}", size=18, weight=ft.FontWeight.BOLD)
        ]),
        ft.Container(dt, expand=True, padding=0) 
    ], expand=True, scroll=ft.ScrollMode.AUTO)

# === MAIN APP ===
def main(page: ft.Page):
    page.title = "CA Study Tracker"
    page.theme_mode = ft.ThemeMode.DARK
    page.theme = ft.Theme(color_scheme_seed=ft.Colors.TEAL)
    page.padding = 10
    
    dh = DataHandler(page)

    body = ft.Container(expand=True)

    def show_dashboard():
        body.content = DashboardView(dh)
        body.update()

    def show_subject_list():
        body.content = SubjectListView(dh, open_subject)
        body.update()

    def open_subject(sheet_id):
        body.content = SubjectDetailView(dh, sheet_id, lambda e: show_subject_list())
        body.update()
        
    def show_settings():
        body.content = ft.Text("Settings Implementation Pending", size=20)
        body.update()

    def navigate(e):
        idx = e.control.selected_index
        if idx == 0: show_dashboard()
        elif idx == 1: show_subject_list()
        elif idx == 2: show_settings()

    nav_rail = ft.NavigationBar(
        destinations=[
            ft.NavigationDestination(icon=ft.icons.DASHBOARD, label="Dash"),
            ft.NavigationDestination(icon=ft.icons.LIST, label="Subjects"),
            ft.NavigationDestination(icon=ft.icons.SETTINGS, label="Settings"),
        ],
        on_change=navigate
    )
    page.navigation_bar = nav_rail
    page.add(body)
    
    # Init
    show_dashboard()

if __name__ == "__main__":
    ft.app(target=main)
