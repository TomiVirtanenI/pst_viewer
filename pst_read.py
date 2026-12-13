# 3. In the installer window, check the Desktop development with C++ workload.
# py -m pip install libpff-python
# import pypff


import os
import re
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from email.message import EmailMessage
from email.utils import format_datetime
import pypff


def _finnish_texts():
    return {
        "app_title": "PST -> EML Vieja",
        "change_language": "English",
        "open_pst": "1. Avaa PST-tiedosto...",
        "select_all": "Valitse kaikki",
        "export_selected": "2. Tallenna valitut (.eml)...",
        "no_file": "Ei avattua tiedostoa",
        "folder": "Kansio",
        "date": "Aika",
        "sender": "Lähettäjä",
        "subject": "Aihe",
        "select_pst": "Valitse PST-tiedosto",
        "all_files": "Kaikki tiedostot",
        "loaded": "Ladattu {count} viestiä (Valitse Ctrl/Shift + klikkaus)",
        "open_error_title": "Virhe avattaessa",
        "open_error": "Tiedostoa ei voitu avata:\n{error}",
        "root_folder": "Juuri",
        "no_subject": "(Ei aihetta)",
        "no_subject_filename": "ei_aihetta",
        "message_filename": "viesti",
        "attachment_filename": "liite_{index}.bin",
        "no_selection_title": "Ei valintaa",
        "no_selection": "Valitse listasta vähintään yksi viesti.",
        "select_output_folder": "Valitse tallennuskansio .eml-tiedostoille",
        "done_title": "Valmis",
        "saved": "Tallennettiin {count} viestiä kansioon:\n{folder}",
    }


def _english_texts():
    return {
        "app_title": "PST to EML Exporter",
        "change_language": "Suomi",
        "open_pst": "1. Open PST file...",
        "select_all": "Select all",
        "export_selected": "2. Save selected (.eml)...",
        "no_file": "No file open",
        "folder": "Folder",
        "date": "Date",
        "sender": "Sender",
        "subject": "Subject",
        "select_pst": "Select a PST file",
        "all_files": "All files",
        "loaded": "Loaded {count} messages (Ctrl/Shift + click to select)",
        "open_error_title": "Error opening file",
        "open_error": "Could not open the file:\n{error}",
        "root_folder": "Root",
        "no_subject": "(No subject)",
        "no_subject_filename": "no_subject",
        "message_filename": "message",
        "attachment_filename": "attachment_{index}.bin",
        "no_selection_title": "No selection",
        "no_selection": "Select at least one message from the list.",
        "select_output_folder": "Select an output folder for .eml files",
        "done_title": "Done",
        "saved": "Saved {count} messages to folder:\n{folder}",
    }


_TEXTS = _english_texts()


def decode_bytes(data):
    """Purkaa tavudatan luettavaksi tekstiksi."""
    if not data:
        return ""
    if isinstance(data, bytes):
        return data.decode("utf-8", errors="replace")
    return str(data)


def safe_filename(text, max_len=60, texts=None):
    """Siivoaa viestin aiheesta turvallisen tiedostonimen."""
    texts = _TEXTS if texts is None else texts
    text = text or texts["no_subject_filename"]
    text = re.sub(r'[\\/*?:"<>|\r\n\t]+', "_", text).strip(" ._")
    return (text[:max_len] or texts["message_filename"])


def build_eml(msg, texts=None):
    """Rakentaa pypff-viestistä standardin .eml-sähköpostiolion."""
    texts = _TEXTS if texts is None else texts
    eml = EmailMessage()

    subject = getattr(msg, "subject", None) or texts["no_subject"]
    sender = getattr(msg, "sender_name", None) or "unknown@example.com"
    delivery_time = getattr(msg, "delivery_time", None)

    eml["Subject"] = subject
    eml["From"] = sender
    if delivery_time:
        try:
            eml["Date"] = format_datetime(delivery_time)
        except Exception:
            eml["Date"] = str(delivery_time)

    # Haetaan teksti- ja HTML-sisältö
    plain_body = decode_bytes(getattr(msg, "plain_text_body", None))
    html_body = decode_bytes(getattr(msg, "html_body", None))

    if plain_body and html_body:
        eml.set_content(plain_body)
        eml.add_alternative(html_body, subtype="html")
    elif html_body:
        eml.set_content(html_body, subtype="html")
    else:
        eml.set_content(plain_body or "")

    # Lisätään liitetiedostot mukaan .eml-pakettiin
    for i in range(msg.number_of_attachments):
        try:
            att = msg.get_attachment(i)
            att_name = (
                getattr(att, "long_filename", None)
                or getattr(att, "filename", None)
                or texts["attachment_filename"].format(index=i)
            )
            att_data = att.read_buffer(att.size)
            eml.add_attachment(
                att_data,
                maintype="application",
                subtype="octet-stream",
                filename=att_name,
            )
        except Exception:
            pass  # Ohitetaan vioittuneet tai järjestelmäliitteet

    return eml


class PstEmlExporterApp:
    def __init__(self, root_win):
        self.root = root_win
        self.lang = "en"
        self.texts = _english_texts()
        self.root.geometry("950x550")

        self.pst = None
        self.messages = []  # Tallennetaan (kansio, pypff_msg) -parit
        self._folder_paths = []

        self._build_ui()
        self._apply_translations()

    def _build_ui(self):
        # Yläpalkki painikkeille
        top_frame = tk.Frame(self.root, pady=8, padx=10)
        top_frame.pack(fill=tk.X)

        self.open_button = tk.Button(top_frame, command=self.open_pst)
        self.open_button.pack(side=tk.LEFT, padx=(0, 8))
        self.select_all_button = tk.Button(top_frame, command=self.select_all)
        self.select_all_button.pack(side=tk.LEFT, padx=(0, 8))
        self.export_button = tk.Button(
            top_frame,
            command=self.export_selected,
            bg="#d9ead3",
        )
        self.export_button.pack(side=tk.LEFT)

        self.language_button = tk.Button(top_frame, command=self._toggle_language)
        self.language_button.pack(side=tk.RIGHT, padx=(8, 0))
        self.status_label = tk.Label(top_frame, fg="gray")
        self.status_label.pack(side=tk.RIGHT)

        # Taulukko viesteille (monivalinta päällä: Ctrl / Shift)
        columns = ("folder", "date", "sender", "subject")
        self.tree = ttk.Treeview(
            self.root, columns=columns, show="headings", selectmode="extended"
        )
        self.tree.column("folder", width=160)
        self.tree.column("date", width=140)
        self.tree.column("sender", width=200)
        self.tree.column("subject", width=400)

        scrollbar = ttk.Scrollbar(self.root, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscroll=scrollbar.set)

        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(10, 0), pady=(0, 10))
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y, padx=(0, 10), pady=(0, 10))

    def _toggle_language(self):
        self.lang = "fi" if self.lang == "en" else "en"
        self.texts = _finnish_texts() if self.lang == "fi" else _english_texts()
        self._apply_translations()

    def _apply_translations(self):
        self.root.title(self.texts["app_title"])
        self.open_button.config(text=self.texts["open_pst"])
        self.select_all_button.config(text=self.texts["select_all"])
        self.export_button.config(text=self.texts["export_selected"])
        self.language_button.config(text=self.texts["change_language"])
        for column in ("folder", "date", "sender", "subject"):
            self.tree.heading(column, text=self.texts[column])
        status = (
            self.texts["loaded"].format(count=len(self.messages))
            if self.pst else self.texts["no_file"]
        )
        self.status_label.config(text=status)
        for row in self.tree.get_children():
            idx = int(row)
            self.tree.set(row, "folder", self._format_folder_path(self._folder_paths[idx]))
            subject = getattr(self.messages[idx], "subject", "") or self.texts["no_subject"]
            self.tree.set(row, "subject", str(subject))

    def _format_folder_path(self, path):
        return "/".join(name or self.texts["root_folder"] for name in path)

    def open_pst(self):
        filepath = filedialog.askopenfilename(
            title=self.texts["select_pst"],
            filetypes=[("Outlook PST", "*.pst"), (self.texts["all_files"], "*.*")],
        )
        if not filepath:
            return

        # Muunnetaan kauttaviivat (/) Windowsin kenoviivoiksi (\)
        filepath = os.path.normpath(filepath)

        # Suljetaan edellinen tiedosto turvallisesti, vaikka se olisi jäänyt puolitiehen
        if self.pst:
            try:
                self.pst.close()
            except Exception:
                pass
            self.pst = None

        self.tree.delete(*self.tree.get_children())
        self.messages.clear()
        self._folder_paths.clear()

        try:
            self.pst = pypff.file()
            self.pst.open(filepath)
            self._walk_folder(self.pst.get_root_folder(), [])

            self.status_label.config(
                text=self.texts["loaded"].format(count=len(self.messages)),
                fg="black",
            )
        except Exception as e:
            self.pst = None
            messagebox.showerror(
                self.texts["open_error_title"], self.texts["open_error"].format(error=e)
            )

    def _walk_folder(self, folder, path):
        folder_name = getattr(folder, "name", "") or ""
        current_path = [*path, folder_name]

        for i in range(folder.number_of_sub_messages):
            msg = folder.get_sub_message(i)
            idx = len(self.messages)
            self.messages.append(msg)
            self._folder_paths.append(current_path)

            date_str = str(getattr(msg, "delivery_time", "") or "")
            sender = str(getattr(msg, "sender_name", "") or "")
            subject = str(getattr(msg, "subject", "") or self.texts["no_subject"])

            self.tree.insert(
                "", tk.END, iid=str(idx),
                values=(self._format_folder_path(current_path), date_str, sender, subject)
            )

        for j in range(folder.number_of_sub_folders):
            self._walk_folder(folder.get_sub_folder(j), current_path)

    def select_all(self):
        self.tree.selection_set(self.tree.get_children())

    def export_selected(self):
        selected_ids = self.tree.selection()
        if not selected_ids:
            messagebox.showwarning(self.texts["no_selection_title"], self.texts["no_selection"])
            return

        out_dir = filedialog.askdirectory(title=self.texts["select_output_folder"])
        if not out_dir:
            return

        saved = 0
        for item_id in selected_ids:
            idx = int(item_id)
            msg = self.messages[idx]
            eml = build_eml(msg, self.texts)

            subject = getattr(msg, "subject", None)
            filename = f"{idx:04d}_{safe_filename(subject, texts=self.texts)}.eml"
            out_path = os.path.join(out_dir, filename)

            with open(out_path, "wb") as f:
                f.write(eml.as_bytes())
            saved += 1

        messagebox.showinfo(
            self.texts["done_title"], self.texts["saved"].format(count=saved, folder=out_dir)
        )


if __name__ == "__main__":
    root = tk.Tk()
    app = PstEmlExporterApp(root)
    root.mainloop()
