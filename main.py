from __future__ import annotations

import customtkinter as ctk

from base_module import BaseExcelModule
from modules.ttrotam_detay import TtrotamDetayModule


class ExcelAutomationApp(ctk.CTk):
    def __init__(self) -> None:
        super().__init__()

        ctk.set_appearance_mode("dark")
        ctk.set_default_color_theme("blue")

        self.title("TTROTAM RAPOR — Excel Otomasyon Merkezi")
        self.geometry("1020x700")
        self.minsize(900, 640)

        self.modules: list[BaseExcelModule] = [
            TtrotamDetayModule(),
        ]
        self.nav_buttons: list[ctk.CTkButton] = []

        self._build_layout()
        if self.modules:
            self.select_module(0)

    def _build_layout(self) -> None:
        self.grid_columnconfigure(1, weight=1)
        self.grid_rowconfigure(0, weight=1)

        # Sol Menü (Sidebar)
        sidebar = ctk.CTkFrame(self, width=220, corner_radius=0)
        sidebar.grid(row=0, column=0, rowspan=2, sticky="nsew")
        sidebar.grid_propagate(False)

        ctk.CTkLabel(
            sidebar,
            text="TTROTAM\nRAPOR",
            font=ctk.CTkFont(size=18, weight="bold"),
            justify="left",
        ).pack(anchor="w", padx=20, pady=(22, 4))

        ctk.CTkLabel(
            sidebar,
            text="Modüller",
            font=ctk.CTkFont(size=12),
            text_color="#9CA3AF",
        ).pack(anchor="w", padx=20, pady=(10, 8))

        for idx, mod in enumerate(self.modules):
            btn = ctk.CTkButton(
                sidebar,
                text=mod.name,
                anchor="w",
                height=38,
                corner_radius=8,
                fg_color="transparent",
                hover_color="#1F2937",
                command=lambda i=idx: self.select_module(i),
            )
            btn.pack(fill="x", padx=12, pady=4)
            self.nav_buttons.append(btn)

        # Sağ Ana Çalışma Alanı
        self.content_area = ctk.CTkFrame(self, corner_radius=0, fg_color="transparent")
        self.content_area.grid(row=0, column=1, sticky="nsew")

        # Alt İşlem Günlüğü (Log Paneli)
        log_container = ctk.CTkFrame(self, height=115, corner_radius=0)
        log_container.grid(row=1, column=1, sticky="ew", padx=16, pady=(0, 12))
        log_container.grid_propagate(False)

        ctk.CTkLabel(
            log_container,
            text="İşlem Günlüğü",
            font=ctk.CTkFont(size=11, weight="bold"),
            text_color="#9CA3AF",
        ).pack(anchor="w", padx=10, pady=(6, 2))

        self.log_box = ctk.CTkTextbox(log_container, font=ctk.CTkFont(size=11))
        self.log_box.pack(fill="both", expand=True, padx=10, pady=(0, 8))
        self.log_box.configure(state="disabled")

    def append_log(self, message: str) -> None:
        self.log_box.configure(state="normal")
        self.log_box.insert("end", f"> {message}\n")
        self.log_box.see("end")
        self.log_box.configure(state="disabled")

    def select_module(self, index: int) -> None:
        for i, btn in enumerate(self.nav_buttons):
            btn.configure(fg_color="#2563EB" if i == index else "transparent")

        for child in self.content_area.winfo_children():
            child.destroy()

        module = self.modules[index]
        module.build_ui(self.content_area, self.append_log)
        self.append_log(f"Modül yüklendi: {module.name}")


if __name__ == "__main__":
    app = ExcelAutomationApp()
    app.mainloop()