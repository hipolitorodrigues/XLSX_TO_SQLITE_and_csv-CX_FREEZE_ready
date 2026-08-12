# Guia de Empacotamento Portátil com cx_Freeze

Sim, é totalmente possível empacotar o projeto em uma aplicação portátil (.exe) usando o **cx_Freeze** de forma que ela rode em qualquer máquina Windows sem necessidade de Python instalado.

Como o painel principal (`app.py`) inicia as ferramentas individuais em processos separados, a melhor estratégia é compilar tanto o painel principal quanto as três ferramentas como executáveis independentes. O painel principal então detectará se está rodando congelado (compilado) e chamará os executáveis `.exe` em vez dos arquivos `.py`.

Abaixo está o roteiro passo a passo e toda a configuração necessária.

---

## 1. Instalar o cx_Freeze no Ambiente Virtual

Primeiro, ative o seu ambiente virtual e instale o `cx_Freeze`:

```powershell
# Ativar o ambiente virtual
env01\Scripts\activate

# Instalar o cx_Freeze
pip install cx_Freeze
```

---

## 2. Ajuste de Código Necessário no `app.py`

Atualmente, o método `launch_script` no `app.py` busca o executável do Python dentro de `env01` para rodar os arquivos `.py`. 

Quando compilada, a máquina de destino não terá a pasta `env01`. Por isso, precisamos ajustar o `app.py` para que, se estiver rodando a partir do executável compilado (`sys.frozen`), ele execute diretamente os arquivos `.exe` correspondentes.

### Mudança proposta no `app.py`:

Substituir o método `launch_script` por:

```python
    def launch_script(self, script_name):
        # Verifica se a aplicação está rodando compilada (frozen) pelo cx_Freeze
        if getattr(sys, 'frozen', False):
            base_dir = os.path.dirname(sys.executable)
            # No executável compilado, os executáveis das ferramentas estarão na mesma pasta
            exe_name = script_name.replace(".py", ".exe")
            exe_path = os.path.join(base_dir, exe_name)
            
            if not os.path.exists(exe_path):
                messagebox.showerror("Erro", f"O executável {exe_name} não foi encontrado!\nCaminho procurado: {exe_path}")
                return
            try:
                subprocess.Popen([exe_path], cwd=base_dir, creationflags=subprocess.CREATE_NO_WINDOW if sys.platform == 'win32' else 0)
            except Exception as e:
                messagebox.showerror("Erro de Inicialização", f"Não foi possível abrir o aplicativo:\n{e}")
        else:
            # Modo de desenvolvimento (executa os scripts .py usando o Python do env01)
            base_dir = os.path.dirname(os.path.abspath(__file__))
            script_path = os.path.join(base_dir, "tools", script_name)
            if not os.path.exists(script_path):
                messagebox.showerror("Erro", f"O script {script_name} não foi encontrado na pasta 'tools'!")
                return
                
            python_exe = os.path.join(base_dir, "env01", "pythonw.exe")
            if not os.path.exists(python_exe):
                python_exe = os.path.join(base_dir, "env01", "Scripts", "pythonw.exe")
            if not os.path.exists(python_exe):
                python_exe = "pythonw"
                
            try:
                subprocess.Popen([python_exe, script_path], cwd=base_dir, creationflags=subprocess.CREATE_NO_WINDOW if sys.platform == 'win32' else 0)
            except Exception as e:
                messagebox.showerror("Erro de Inicialização", f"Não foi possível abrir o aplicativo:\n{e}")
```

---

## 3. Criar o Arquivo de Configuração `setup.py`

Crie um arquivo chamado `setup.py` na raiz do projeto. Ele instruirá o `cx_Freeze` a compilar os 4 executáveis e incluir a pasta `assets/`.

### Conteúdo do `setup.py`:

```python
import sys
import os
from cx_Freeze import setup, Executable

# Atalho para omitir o terminal no Windows (gui)
base = None
if sys.platform == "win32":
    base = "gui"

# Configurações do Build
build_exe_options = {
    "packages": ["os", "sys", "tkinter", "pandas", "openpyxl"],
    "includes": [],
    "include_files": [
        ("assets", "assets"),  # Copia a pasta assets para o diretório de destino
    ],
    "excludes": [],
}

setup(
    name="Planilhas e Dados Suite",
    version="1.0",
    description="Suite de Conversao de Planilhas e Dados",
    options={"build_exe": build_exe_options},
    executables=[
        # 1. Painel Principal (Launcher)
        Executable("app.py", base=base, target_name="Planilhas_e_Dados.exe"),
        
        # 2. Ferramenta Excel para CSV
        Executable("tools/Converter_xlsx_para_csv.py", base=base, target_name="Converter_xlsx_para_csv.exe"),
        
        # 3. Ferramenta CSV para Excel
        Executable("tools/Converter_csv_para_xlsx.py", base=base, target_name="Converter_csv_para_xlsx.exe"),
        
        # 4. Ferramenta Excel para SQLite
        Executable("tools/Converter_xlsx_para_sqlite.py", base=base, target_name="Converter_xlsx_para_sqlite.exe"),
    ],
)
```

---

## 4. Compilar o Projeto

Com o `setup.py` criado e o código do `app.py` ajustado, execute o seguinte comando no terminal (com o `env01` ativo):

```powershell
python setup.py build
```

### Estrutura Gerada
O comando criará uma pasta chamada `build/exe.win-amd64-3.x/` (onde `3.x` é a versão do seu Python) contendo:
* `Planilhas_e_Dados.exe` (Executável principal)
* `Converter_xlsx_para_csv.exe`
* `Converter_csv_para_xlsx.exe`
* `Converter_xlsx_para_sqlite.exe`
* Pasta `assets/` (com os ícones)
* Arquivos DLL e bibliotecas compartilhadas essenciais do Python/Pandas/Tkinter.

Basta compactar essa pasta gerada em um `.zip` e distribuí-la. Qualquer máquina Windows poderá executar o `Planilhas_e_Dados.exe` sem precisar de instalação de Python ou dependências.
