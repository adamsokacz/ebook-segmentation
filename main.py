
import tkinter as tk
from tkinter import filedialog, ttk, messagebox
import time, os, threading
from ebooklib import epub
from bs4 import BeautifulSoup
from TTS.api import TTS
from pydub import AudioSegment

class TextToSpeechApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Offline Text-to-Speech (Coqui-TTS)")

        # Initialize variables
        self.model_var = tk.StringVar(value="tts_models/en/ljspeech/tacotron2-DDC")
        self.file_path = tk.StringVar()
        self.chapter_split = tk.BooleanVar(value=False)
        self.output_format = tk.StringVar(value=".wav")

        # Components
        ttk.Label(root, text="Select text or EPUB file:").grid(row=0, column=0, sticky="w", padx=8, pady=4)
        ttk.Entry(root, textvariable=self.file_path, width=40).grid(row=0, column=1, padx=8)
        ttk.Button(root, text="Browse", command=self.pick_file).grid(row=0, column=2, padx=8)

        ttk.Label(root, text="Select voice model:").grid(row=1, column=0, sticky="w", padx=8, pady=4)
        self.model_menu = ttk.Combobox(root, textvariable=self.model_var, width=37, state="readonly")
        self.model_menu["values"] = [
            "tts_models/en/ljspeech/tacotron2-DDC",
            "tts_models/en/vctk/vits",
            "tts_models/en/jenny/jenny",
            "tts_models/en/ljspeech/glow-tts"
        ]
        self.model_menu.grid(row=1, column=1, columnspan=2, padx=8, pady=4)
        self.model_menu.current(0)

        self.preview_btn = ttk.Button(root, text="Preview Voice", command=self.preview_voice)
        self.preview_btn.grid(row=2, column=1, sticky="w", padx=8)

        ttk.Checkbutton(root, text="Generate chapter-by-chapter (EPUB only)", variable=self.chapter_split)\
            .grid(row=3, column=0, columnspan=3, sticky="w", padx=8, pady=4)

        ttk.Label(root, text="Output format:").grid(row=4, column=0, sticky="w", padx=8, pady=4)
        ttk.Combobox(root, textvariable=self.output_format, values=[".wav", ".mp3", ".m4a"], width=10, state="readonly")\
            .grid(row=4, column=1, sticky="w", padx=8, pady=4)

        ttk.Label(root, text="Progress:").grid(row=5, column=0, sticky="w", padx=8, pady=4)
        self.progress = ttk.Progressbar(root, orient="horizontal", mode="determinate", length=300)
        self.progress.grid(row=5, column=1, padx=8, pady=4)
        self.eta_label = ttk.Label(root, text="")
        self.eta_label.grid(row=5, column=2, sticky="w")

        self.status_label = ttk.Label(root, text="")
        self.status_label.grid(row=6, column=1, sticky="w")

        self.generate_btn = ttk.Button(root, text="Generate Audio", command=self.start_thread)
        self.generate_btn.grid(row=7, column=1, pady=10)

        self.tts = None

    # -------------- UI Controls --------------
    def set_processing_state(self, active: bool):
        state = "disabled" if active else "normal"
        self.generate_btn.config(state=state)
        self.preview_btn.config(state=state)
        self.status_label.config(text="Processing..." if active else "")
        self.root.update_idletasks()

    def start_thread(self):
        threading.Thread(target=self.convert_text, daemon=True).start()

    # -------------- File Handling --------------
    def pick_file(self):
        path = filedialog.askopenfilename(filetypes=[("Supported Files", "*.txt *.epub")])
        if path:
            self.file_path.set(path)

    def read_epub(self, path):
        book = epub.read_epub(path)
        chapters = []
        for item in book.get_items():
            if item.media_type == "application/xhtml+xml":
                soup = BeautifulSoup(item.get_body_content(), "html.parser")
                text = soup.get_text(separator="\n").strip()
                if text:
                    chapters.append(text)
        return chapters

    def read_text_from_file(self, path):
        ext = os.path.splitext(path)[1].lower()
        if ext == ".txt":
            with open(path, "r", encoding="utf-8") as f:
                return [f.read().strip()]
        elif ext == ".epub":
            return self.read_epub(path)
        else:
            raise ValueError("Unsupported file format")

    # -------------- Model Init --------------
    def ensure_model_loaded(self):
        model_name = self.model_var.get()
        try:
            self.tts = TTS(model_name=model_name, progress_bar=False)
        except Exception:
            messagebox.showerror("Error", f"Voice '{model_name}' failed to load. Try another voice.")
            self.tts = TTS(model_name="tts_models/en/ljspeech/tacotron2-DDC", progress_bar=False)

    # -------------- Preview Voice --------------
    def preview_voice(self):
        threading.Thread(target=self._preview_worker, daemon=True).start()

    def _preview_worker(self):
        self.set_processing_state(True)
        self.ensure_model_loaded()
        text = "This is a preview of the selected Coqui voice."
        self.tts.tts_to_file(text=text, file_path="preview.wav")
        os.system("open preview.wav")
        self.set_processing_state(False)

    # -------------- Conversion --------------
    def convert_text(self):
        path = self.file_path.get()
        if not path or not os.path.isfile(path):
            messagebox.showerror("Error", "Please select a valid text or EPUB file.")
            return

        self.set_processing_state(True)
        start_time = time.time()

        try:
            sections = self.read_text_from_file(path)
        except Exception as e:
            self.set_processing_state(False)
            messagebox.showerror("Error", f"Failed to read file:\n{e}")
            return

        if not sections:
            self.set_processing_state(False)
            messagebox.showerror("Error", "File is empty or unreadable.")
            return

        self.ensure_model_loaded()

        base = os.path.splitext(path)[0]
        is_epub = path.lower().endswith(".epub")
        total = len(sections) if (self.chapter_split.get() and is_epub) else 1
        self.progress["value"] = 0
        self.progress["maximum"] = total

        # Single file
        if not (self.chapter_split.get() and is_epub):
            text = "\n".join(sections)
            out_path = base + ".wav"
            self.tts.tts_to_file(text=text, file_path=out_path)
            self.convert_with_ffmpeg(out_path)
            self.progress["value"] = total
            self.update_eta(start_time, total, total)
            self.set_processing_state(False)
            messagebox.showinfo("Done", f"Audio saved to:\n{base + self.output_format.get()}")
            return

        # Chapter-by-chapter
        out_dir = base + "_chapters"
        os.makedirs(out_dir, exist_ok=True)
        for idx, text in enumerate(sections, 1):
            out_path = os.path.join(out_dir, f"chapter_{idx:03d}.wav")
            self.tts.tts_to_file(text=text, file_path=out_path)
            self.convert_with_ffmpeg(out_path)
            self.progress["value"] = idx
            self.update_eta(start_time, idx, total)
            self.root.update_idletasks()

        self.set_processing_state(False)
        messagebox.showinfo("Done", f"Chapters saved in folder:\n{out_dir}")

    # -------------- Helpers --------------
    def convert_with_ffmpeg(self, wav_path):
        """Convert wav to selected output format using ffmpeg via pydub."""
        fmt = self.output_format.get()
        if fmt == ".wav":
            return
        audio = AudioSegment.from_wav(wav_path)
        target_path = os.path.splitext(wav_path)[0] + fmt
        if fmt == ".mp3":
            audio.export(target_path, format="mp3", bitrate="192k")
        elif fmt == ".m4a":
            audio.export(target_path, format="ipod")
        os.remove(wav_path)

    def update_eta(self, start_time, current, total):
        elapsed = time.time() - start_time
        if current > 0:
            rate = elapsed / current
            remaining = (total - current) * rate
            self.eta_label.config(text=f"ETA: {remaining:,.1f}s")


if __name__ == "__main__":
    root = tk.Tk()
    app = TextToSpeechApp(root)
    root.mainloop()
