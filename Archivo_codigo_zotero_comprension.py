import os
import subprocess
import shutil

# === SET THIS TO YOUR ZOTERO STORAGE FOLDER ===
ZOTERO_STORAGE = r"C:\Users\UserAdmPruebas\Zotero\storage" #Modificada la ruta

# Ghostscript compression settings
GS_QUALITY = "/ebook"  # options: /screen /ebook /printer /prepress


def compress_pdf(input_path, output_path):
    """
    Compress PDF using Ghostscript.
    """
    try:
        subprocess.run([
            "gswin64c", #modificado el gs por gswin64c
            "-sDEVICE=pdfwrite",
            "-dCompatibilityLevel=1.4",
            f"-dPDFSETTINGS={GS_QUALITY}",
            "-dNOPAUSE",
            "-dQUIET",
            "-dBATCH",
            f"-sOutputFile={output_path}",
            input_path
        ], check=True)

        return True

    except Exception as e:
        print("ERROR compressing:", input_path, "|", e)
        return False


def get_pdf_paths(root):
    for dirpath, dirnames, filenames in os.walk(root):
        for filename in filenames:
            if filename.lower().endswith(".pdf"):
                yield os.path.join(dirpath, filename)


def format_size(bytes_value):
    for unit in ["B", "KB", "MB", "GB"]:
        if bytes_value < 1024:
            return f"{bytes_value:.2f}{unit}"

        bytes_value /= 1024


# MAIN
total_saved = 0
pdf_list = list(get_pdf_paths(ZOTERO_STORAGE))

print(f"Found {len(pdf_list)} PDFs")

for pdf_path in pdf_list:
    size_before = os.path.getsize(pdf_path)

    tmp_output = pdf_path + ".compressed.pdf"

    success = compress_pdf(pdf_path, tmp_output)

    if not success or not os.path.exists(tmp_output):
        continue

    size_after = os.path.getsize(tmp_output)

    # Only replace if smaller
    if size_after < size_before:
        # Backup (optional)
        # shutil.copy(pdf_path, pdf_path + ".backup")

        shutil.move(tmp_output, pdf_path)
        saved = size_before - size_after
        total_saved += saved

        print(f"Compressed: {pdf_path} | saved {format_size(saved)}")

    else:
        os.remove(tmp_output)
        print(f"Skipped (larger): {pdf_path}")


print("\n=== DONE ===")
print("Total saved:", format_size(total_saved))