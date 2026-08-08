import tkinter as tk
from tkinter import filedialog, messagebox
from docx2pdf import convert
import os
import sys

def selecionar_e_converter():
    root = tk.Tk()
    root.withdraw()

    # Redireciona o stdout e stderr para o nada (resolve o erro 'NoneType' object has no attribute 'write')
    if sys.executable.endswith("exe"):
        sys.stdout = open(os.devnull, 'w')
        sys.stderr = open(os.devnull, 'w')

    arquivos = filedialog.askopenfilenames(
        title="Selecione os arquivos Word",
        filetypes=[("Arquivos Word", "*.docx")]
    )

    if not arquivos:
        return

    try:
        for caminho_arquivo in arquivos:
            # O parâmetro keep_active=True ajuda a evitar conflitos com o Word aberto
            convert(caminho_arquivo)

        messagebox.showinfo("Concluído", f"{len(arquivos)} arquivo(s) convertido(s) com sucesso!")
        
    except Exception as e:
        messagebox.showerror("Erro", f"Ocorreu um erro durante a conversão: {e}")
    
    finally:
        root.destroy()

if __name__ == "__main__":
    selecionar_e_converter()