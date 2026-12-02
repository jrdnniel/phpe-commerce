from pathlib import Path
import tkinter as tk
from tkinter import filedialog
import warnings

warnings.filterwarnings("ignore", category=FutureWarning, module="fitz")

from pdf2docx import Converter


def pilih_dan_konversi_pdf() -> None:
  root = tk.Tk()
  root.withdraw()  # Sembunyikan jendela kosong tkinter
  root.attributes("-topmost", True)  # Munculkan dialog di paling depan

  pdf_terpilih = filedialog.askopenfilename(
      title="Pilih file PDF",
      filetypes=[("PDF Files", "*.pdf"), ("All Files", "*.*")],
  )

  if not pdf_terpilih:
    print("Tidak ada file PDF yang dipilih. Proses dibatalkan.")
    return

  src = Path(pdf_terpilih)
  docx_tujuan = filedialog.asksaveasfilename(
      title="Simpan hasil DOCX sebagai",
      initialdir=str(src.parent),
      initialfile=f"{src.stem}.docx",
      defaultextension=".docx",
      filetypes=[("Word Document", "*.docx")],
  )

  if not docx_tujuan:
    print("Lokasi penyimpanan DOCX dibatalkan.")
    return

  dst = Path(docx_tujuan)
  dst.parent.mkdir(parents=True, exist_ok=True)

  cv = Converter(str(src))
  try:
    cv.convert(str(dst), start=0, end=None)
  finally:
    cv.close()

  print(f"Berhasil mengonversi:\n  Input : {src}\n  Output: {dst}")


if __name__ == "__main__":
  pilih_dan_konversi_pdf()