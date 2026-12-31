import os
import tkinter as tk
from tkinter import ttk, messagebox

import main

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
DATA_DIR = os.path.join(BASE_DIR, "data")
NO_SYSTEM_LABEL = "(Kein Mapping / automatisch)"


def launch_paste_viewer(import_dir=DATA_DIR):
    """Öffnet ein Popup-Fenster zum Einfügen von HL7-, EXPOPA10-, TXT- oder DAT-Texten.
    Erkennt Format und System automatisch, wendet die passende .map-Datei an und öffnet
    eine temporäre Excel-Datei."""
    root = tk.Tk()
    root.title("HL7-Helper – Text einfügen & in Excel öffnen")
    root.geometry("900x620")
    root.minsize(680, 440)

    systems = main.list_available_systems(import_dir)
    system_choices = [NO_SYSTEM_LABEL] + systems

    detected_ext_var = tk.StringVar(value="—")
    selected_system_var = tk.StringVar(value=NO_SYSTEM_LABEL)
    mapping_info_var = tk.StringVar(value="—")
    reason_var = tk.StringVar(value="Text einfügen (Ctrl+V) oder aus Zwischenablage laden…")
    status_var = tk.StringVar(value="Bereit. Tipp: Ctrl+Enter öffnet direkt in Excel.")

    state = {
        "manual_override": False,
        "after_id": None,
        "detected_ext": None,
    }

    # --- Kopfbereich: Live-Erkennung ---
    top_frame = ttk.LabelFrame(root, text="Automatische Erkennung", padding=(10, 8))
    top_frame.pack(fill="x", padx=12, pady=(10, 6))

    ttk.Label(top_frame, text="Format:").grid(row=0, column=0, sticky="w", padx=(0, 6))
    ttk.Label(top_frame, textvariable=detected_ext_var, font=("Segoe UI", 9, "bold"), width=10).grid(
        row=0, column=1, sticky="w", padx=(0, 16)
    )

    ttk.Label(top_frame, text="System:").grid(row=0, column=2, sticky="w", padx=(0, 6))
    system_combo = ttk.Combobox(
        top_frame,
        textvariable=selected_system_var,
        values=system_choices,
        state="readonly",
        width=26,
    )
    system_combo.grid(row=0, column=3, sticky="w", padx=(0, 16))

    ttk.Label(top_frame, text="Mapping:").grid(row=0, column=4, sticky="w", padx=(0, 6))
    ttk.Label(top_frame, textvariable=mapping_info_var, font=("Segoe UI", 9, "italic")).grid(
        row=0, column=5, sticky="w"
    )

    ttk.Label(top_frame, text="Hinweis:").grid(row=1, column=0, sticky="w", pady=(6, 0), padx=(0, 6))
    ttk.Label(top_frame, textvariable=reason_var, foreground="#1F4E79").grid(
        row=1, column=1, columnspan=5, sticky="w", pady=(6, 0)
    )
    top_frame.columnconfigure(5, weight=1)

    # --- Hauptbereich: Eingabefeld ---
    text_frame = ttk.Frame(root, padding=(12, 4))
    text_frame.pack(fill="both", expand=True)

    y_scroll = ttk.Scrollbar(text_frame, orient="vertical")
    x_scroll = ttk.Scrollbar(text_frame, orient="horizontal")
    text_widget = tk.Text(
        text_frame,
        wrap="none",
        font=("Consolas", 10),
        undo=True,
        yscrollcommand=y_scroll.set,
        xscrollcommand=x_scroll.set,
    )
    y_scroll.config(command=text_widget.yview)
    x_scroll.config(command=text_widget.xview)

    text_widget.grid(row=0, column=0, sticky="nsew")
    y_scroll.grid(row=0, column=1, sticky="ns")
    x_scroll.grid(row=1, column=0, sticky="ew")
    text_frame.rowconfigure(0, weight=1)
    text_frame.columnconfigure(0, weight=1)

    def update_mapping_label():
        sys_val = selected_system_var.get()
        sys_name = None if sys_val == NO_SYSTEM_LABEL else sys_val
        map_path = main.find_system_mapping_file(sys_name, import_dir=import_dir) if sys_name else None
        parts = []
        if map_path:
            parts.append(os.path.basename(map_path))
        if state["detected_ext"] == ".hl7":
            _, _, _, hl7_g_path = main.load_global_mappings(import_dir=import_dir)
            if hl7_g_path:
                parts.append(os.path.basename(hl7_g_path))
        mapping_info_var.set(" + ".join(parts) if parts else "Kein .map-File")

    def run_detection():
        state["after_id"] = None
        raw = text_widget.get("1.0", "end-1c")
        if not raw.strip():
            state["detected_ext"] = None
            state["manual_override"] = False
            detected_ext_var.set("—")
            selected_system_var.set(NO_SYSTEM_LABEL)
            mapping_info_var.set("—")
            reason_var.set("Text einfügen (Ctrl+V) oder aus Zwischenablage laden…")
            return

        ext = main.detect_extension_from_text(raw)
        state["detected_ext"] = ext
        detected_ext_var.set(ext.lstrip(".").upper() if ext else "Unbekannt")

        sys_name, reason, _candidates = main.detect_system_from_text(raw, ext=ext, import_dir=import_dir)
        reason_var.set(reason)

        if not state["manual_override"]:
            if sys_name and sys_name in systems:
                selected_system_var.set(sys_name)
            else:
                selected_system_var.set(NO_SYSTEM_LABEL)

        update_mapping_label()

    def schedule_detection(_event=None):
        if state["after_id"] is not None:
            root.after_cancel(state["after_id"])
        state["after_id"] = root.after(150, run_detection)

    def on_system_changed(_event=None):
        state["manual_override"] = True
        update_mapping_label()

    def paste_from_clipboard():
        try:
            clip = root.clipboard_get()
        except tk.TclError:
            messagebox.showwarning("Zwischenablage leer", "Die Zwischenablage enthält keinen Text.")
            return
        state["manual_override"] = False
        text_widget.delete("1.0", "end")
        text_widget.insert("1.0", clip)
        run_detection()
        status_var.set("Text aus Zwischenablage eingefügt.")

    def clear_text():
        state["manual_override"] = False
        text_widget.delete("1.0", "end")
        run_detection()
        status_var.set("Eingabefeld geleert.")
        text_widget.focus_set()

    def open_in_excel(_event=None):
        raw = text_widget.get("1.0", "end-1c")
        if not raw.strip():
            messagebox.showwarning("Kein Text", "Bitte zuerst einen HL7-, OPA-, TXT- oder DAT-Text einfügen.")
            return

        # Sicherstellen, dass aktuelle Erkennung gelaufen ist
        if state["after_id"] is not None:
            root.after_cancel(state["after_id"])
            run_detection()

        ext = state["detected_ext"] or main.detect_extension_from_text(raw)
        if not ext:
            messagebox.showerror(
                "Format nicht erkannt",
                "Das Dateiformat konnte nicht erkannt werden.\n"
                "Unterstützt werden HL7 (MSH|...), EXPOPA10/OPA, DAT (|) und TXT (;)."
            )
            return

        sys_val = selected_system_var.get()
        sys_name = None if sys_val == NO_SYSTEM_LABEL else sys_val

        try:
            out_path, used_sys, used_ext, used_map = main.open_pasted_text_in_excel(
                raw,
                system_name=sys_name,
                ext=ext,
                import_dir=import_dir,
                auto_open=True,
            )
            map_name = os.path.basename(used_map) if used_map else "kein .map"
            status_var.set(
                f"Geöffnet: {os.path.basename(out_path)} "
                f"[System: {used_sys or '—'}, Format: {used_ext}, Mapping: {map_name}]"
            )
        except Exception as e:
            messagebox.showerror("Fehler beim Erzeugen der Excel-Datei", str(e))
            status_var.set(f"Fehler: {e}")

    # --- Fussbereich: Buttons & Status ---
    btn_frame = ttk.Frame(root, padding=(12, 8))
    btn_frame.pack(fill="x")

    ttk.Button(btn_frame, text="Aus Zwischenablage einfügen", command=paste_from_clipboard).pack(
        side="left", padx=(0, 8)
    )
    ttk.Button(btn_frame, text="Leeren", command=clear_text).pack(side="left")

    open_btn = ttk.Button(btn_frame, text="In Excel öffnen  (Ctrl+Enter)", command=open_in_excel)
    open_btn.pack(side="right")

    status_bar = ttk.Label(root, textvariable=status_var, relief="sunken", anchor="w", padding=(8, 4))
    status_bar.pack(fill="x", side="bottom")

    system_combo.bind("<<ComboboxSelected>>", on_system_changed)
    text_widget.bind("<KeyRelease>", schedule_detection)
    text_widget.bind("<<Paste>>", lambda _e: (state.__setitem__("manual_override", False), schedule_detection()))
    root.bind("<Control-Return>", open_in_excel)

    text_widget.focus_set()
    root.mainloop()


if __name__ == "__main__":
    launch_paste_viewer()
