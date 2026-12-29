import os, shutil

files = sorted(os.listdir("."))
print("Files in cwd:", [f for f in files if f.endswith(".py")])

if os.path.exists("app.py"):
    with open("app.py", "r", encoding="utf-8") as f:
        code = f.read()
    lines = code.splitlines()
    print(f"app.py exists: {len(lines)} lines")
    print("Has gerar_justificativa_tecnica_escala_laudo:", "def gerar_justificativa_tecnica_escala_laudo(" in code)
    print("Has diagnosticar_lacunas_escala_para_busca:", "def diagnosticar_lacunas_escala_para_busca(" in code)
    print("Has PASTA_FERRAMENTAS_DRIVE:", "PASTA_FERRAMENTAS_DRIVE" in code)
    print("Has deduplicar_dataframe_inteligente:", "def deduplicar_dataframe_inteligente(" in code)
    compile(code, "app.py", "exec")
    # Re-write app.py so it gets exported cleanly with a fresh file tag
    with open("app.py", "w", encoding="utf-8") as f:
        f.write(code)
    print("Re-saved and verified app.py successfully.")
else:
    print("app.py NOT FOUND!")