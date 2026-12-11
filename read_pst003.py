import os
import re
import tkinter as tk
from tkinter import ttk, filedialog, messagebox
from email.message import EmailMessage
from email.utils import format_datetime
import pypff


def decode_bytes(data):
    """Purkaa tavudatan luettavaksi tekstiksi."""
    if not data:
        return ""
    if isinstance(data, bytes):
        return data.decode("utf-8", errors="replace")
    return str(data)


def safe_filename(text, max_len=60):
    """Siivoaa viestin aiheesta turvallisen tiedostonimen."""
    text = text or "ei_aihetta"
    text = re.sub(r'[\\/*?:"<>|\r\n\t]+', "_", text).strip(" ._")
    return (text[:max_len] or "viesti")


def build_eml(msg):
    """Rakentaa pypff-viestistä standardin .eml-sähköpostiolion."""
    eml = EmailMessage()

    subject = getattr(msg, "subject", None) or "(Ei aihetta)"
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
                or f"liite_{i}.bin"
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
        self.root.title("PST -> EML Vieja")
        self.root.geometry("950x550")

        self.pst = None
        self.messages = []  # Tallennetaan (kansio, pypff_msg) -parit

        self._build_ui()

    def _build_ui(self):
        # Yläpalkki painikkeille
        top_frame = tk.Frame(self.root, pady=8, padx=10)
        top_frame.pack(fill=tk.X)

        tk.Button(top_frame, text="1. Avaa PST-tiedosto...", command=self.open_pst).pack(
            side=tk.LEFT, padx=(0, 8)
        )
        tk.Button(top_frame, text="Valitse kaikki", command=self.select_all).pack(
            side=tk.LEFT, padx=(0, 8)
        )
        tk.Button(
            top_frame,
            text="2. Tallenna valitut (.eml)...",
            command=self.export_selected,
            bg="#d9ead3",
        ).pack(side=tk.LEFT)

        self.status_label = tk.Label(top_frame, text="Ei avattua tiedostoa", fg="gray")
        self.status_label.pack(side=tk.RIGHT)

        # Taulukko viesteille (monivalinta päällä: Ctrl / Shift)
        columns = ("folder", "date", "sender", "subject")
        self.tree = ttk.Treeview(
            self.root, columns=columns, show="headings", selectmode="extended"
        )
        self.tree.heading("folder", text="Kansio")
        self.tree.heading("date", text="Aika")
        self.tree.heading("sender", text="Lähettäjä")
        self.tree.heading("subject", text="Aihe")

        self.tree.column("folder", width=160)
        self.tree.column("date", width=140)
        self.tree.column("sender", width=200)
        self.tree.column("subject", width=400)

        scrollbar = ttk.Scrollbar(self.root, orient=tk.VERTICAL, command=self.tree.yview)
        self.tree.configure(yscroll=scrollbar.set)

        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True, padx=(10, 0), pady=(0, 10))
        scrollbar.pack(side=tk.RIGHT, fill=tk.Y, padx=(0, 10), pady=(0, 10))

    def open_pst(self):
        filepath = filedialog.askopenfilename(
            title="Valitse PST-tiedosto",
            filetypes=[("Outlook PST", "*.pst"), ("Kaikki tiedostot", "*.*")],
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

        try:
            self.pst = pypff.file()
            self.pst.open(filepath)
            self._walk_folder(self.pst.get_root_folder(), "")

            self.status_label.config(
                text=f"Ladattu {len(self.messages)} viestiä (Valitse Ctrl/Shift + klikkaus)",
                fg="black",
            )
        except Exception as e:
            self.pst = None
            messagebox.showerror("Virhe avattaessa", f"Tiedostoa ei voitu avata:\n{e}")

    def _walk_folder(self, folder, path):
        folder_name = getattr(folder, "name", "") or "Juuri"
        current_path = f"{path}/{folder_name}" if path else folder_name

        for i in range(folder.number_of_sub_messages):
            msg = folder.get_sub_message(i)
            idx = len(self.messages)
            self.messages.append(msg)

            date_str = str(getattr(msg, "delivery_time", "") or "")
            sender = str(getattr(msg, "sender_name", "") or "")
            subject = str(getattr(msg, "subject", "") or "(Ei aihetta)")

            self.tree.insert(
                "", tk.END, iid=str(idx), values=(current_path, date_str, sender, subject)
            )

        for j in range(folder.number_of_sub_folders):
            self._walk_folder(folder.get_sub_folder(j), current_path)

    def select_all(self):
        self.tree.selection_set(self.tree.get_children())

    def export_selected(self):
        selected_ids = self.tree.selection()
        if not selected_ids:
            messagebox.showwarning("Ei valintaa", "Valitse listasta vähintään yksi viesti.")
            return

        out_dir = filedialog.askdirectory(title="Valitse tallennuskansio .eml-tiedostoille")
        if not out_dir:
            return

        saved = 0
        for item_id in selected_ids:
            idx = int(item_id)
            msg = self.messages[idx]
            eml = build_eml(msg)

            subject = getattr(msg, "subject", None)
            filename = f"{idx:04d}_{safe_filename(subject)}.eml"
            out_path = os.path.join(out_dir, filename)

            with open(out_path, "wb") as f:
                f.write(eml.as_bytes())
            saved += 1

        messagebox.showinfo("Valmis", f"Tallennettiin {saved} viestiä kansioon:\n{out_dir}")


if __name__ == "__main__":
    root = tk.Tk()
    app = PstEmlExporterApp(root)
    root.mainloop()
