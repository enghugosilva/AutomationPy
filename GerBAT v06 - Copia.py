import os
import re
import pandas as pd
import threading
from tkinter import *
from tkinter import filedialog, ttk


def limpar(valor):
    if isinstance(valor, str):
        return re.sub(r'[^\x00-\x7F]+', '', valor).strip()
    return str(valor).strip()


class ValidadorApp:
    def __init__(self, root):
        self.root = root
        self.root.title("Validador de Arquivos .xlsb")
        self.root.geometry("600x550")
        self.root.resizable(False, False)

        self.arquivos = []
        self.df_todos = pd.DataFrame()
        self.meses_encontrados = set()
        self.linhas_total = 0
        self.pasta = ""

        # Botões da interface
        self.btn_selecionar = Button(root, text="📂 Selecionar Pasta", font=("Arial", 12),
                                     command=self.selecionar_pasta)
        self.btn_selecionar.pack(pady=10)

        self.btn_medias = Button(root, text="📊 Gerar Média por Alimentador", font=("Arial", 12),
                                 command=self.gerar_medias, state=DISABLED)
        self.btn_medias.pack(pady=5)

        self.btn_manobras = Button(root, text="⚠️ Gerar Relatório de Manobras", font=("Arial", 12),
                                   command=self.gerar_relatorio_manobras, state=DISABLED)
        self.btn_manobras.pack(pady=5)

        self.label_status = Label(root, text="", font=("Arial", 10))
        self.label_status.pack()

        self.progress_bar = ttk.Progressbar(root, orient="horizontal", length=500, mode="determinate")
        self.progress_bar.pack(pady=10)

        self.output_text = Text(root, height=20, width=70, state=DISABLED)
        self.output_text.pack(pady=10)

    def log(self, texto):
        self.output_text.config(state=NORMAL)
        self.output_text.insert(END, texto + "\n")
        self.output_text.yview(END)
        self.output_text.config(state=DISABLED)

    def selecionar_pasta(self):
        self.pasta = filedialog.askdirectory(title="Selecione a pasta com arquivos .xlsb")
        if self.pasta:
            self.btn_selecionar.config(state=DISABLED)
            self.label_status.config(text="Lendo arquivos...")
            threading.Thread(target=self.ler_arquivos, daemon=True).start()

    def ler_arquivos(self):
        self.arquivos = [f for f in os.listdir(self.pasta) if f.endswith('.xlsb')]
        total = len(self.arquivos)

        if total == 0:
            self.label_status.config(text="Nenhum arquivo .xlsb encontrado.")
            self.btn_selecionar.config(state=NORMAL)
            return

        self.progress_bar["maximum"] = total
        self.meses_encontrados.clear()
        self.linhas_total = 0
        self.df_todos = pd.DataFrame()

        for i, arquivo in enumerate(self.arquivos, 1):
            self.label_status.config(text=f"Lendo: {arquivo} ({i}/{total})")
            self.progress_bar["value"] = i
            self.root.update_idletasks()

            caminho = os.path.join(self.pasta, arquivo)
            try:
                df = pd.read_excel(
                    caminho,
                    sheet_name='Base',
                    engine='pyxlsb',
                    usecols='A,B,D,G,N,O',
                    dtype=str
                )

                df.columns = ['Data', 'Hora', 'Subestacao', 'Alimentador', 'P_Ativa', 'P_Reativa']

                for col in ['Data', 'Hora', 'Subestacao', 'Alimentador']:
                    df[col] = df[col].apply(limpar)

                try:
                    df['DataValida'] = pd.to_datetime(df['Data'].astype(float), origin='1899-12-30', unit='d', errors='coerce')
                except:
                    df['DataValida'] = pd.to_datetime(df['Data'], format='%d/%m/%Y', errors='coerce')

                try:
                    df['HoraValida'] = pd.to_timedelta(df['Hora'].astype(float), unit='d')
                except:
                    df['HoraValida'] = pd.to_datetime(df['Hora'], format='%H:%M:%S', errors='coerce').dt.time
                    df['HoraValida'] = pd.to_timedelta(df['HoraValida'].astype(str))

                df['DataHora'] = df['DataValida'] + df['HoraValida']

                # ⚠️ Conversão de MW para kW (ativa) e MVAr para kVAr (reativa)
                df['P_Ativa'] = pd.to_numeric(df['P_Ativa'], errors='coerce') * 1000
                df['P_Reativa'] = pd.to_numeric(df['P_Reativa'], errors='coerce') * 1000

                meses_validos = df['DataValida'].dropna().dt.strftime('%b/%Y').unique()
                self.meses_encontrados.update(meses_validos)

                self.linhas_total += len(df)
                self.df_todos = pd.concat([self.df_todos, df], ignore_index=True)

            except Exception as e:
                self.log(f"❌ Erro ao ler {arquivo}: {e}")

        self.label_status.config(text="Leitura concluída.")
        self.btn_selecionar.config(state=NORMAL)
        self.btn_medias.config(state=NORMAL)
        self.btn_manobras.config(state=NORMAL)

    def gerar_medias(self):
        if self.df_todos.empty:
            self.log("⚠️ Nenhum dado carregado.")
            return

        self.label_status.config(text="Gerando arquivo de médias...")

        df = self.df_todos.dropna(subset=['DataValida', 'HoraValida', 'P_Ativa', 'P_Reativa', 'Alimentador', 'Subestacao']).copy()

        def definir_patamar(hora_timedelta):
            total_segundos = hora_timedelta.total_seconds()
            if 60 <= total_segundos <= 21600:
                return 'Madrugada'
            elif 21660 <= total_segundos <= 43200:
                return 'Manhã'
            elif 43260 <= total_segundos <= 64800:
                return 'Tarde'
            else:
                return 'Noite'

        df['Patamar'] = df['HoraValida'].apply(definir_patamar)
        df['MesAno'] = df['DataValida'].dt.strftime('%Y-%m')

        medias = df.groupby(
            ['Subestacao', 'Alimentador', 'MesAno', 'Patamar']
        )[['P_Ativa', 'P_Reativa']].mean().reset_index()

        medias['MesAnoFormatado'] = pd.to_datetime(medias['MesAno'] + "-01").dt.strftime('%b/%Y')
        medias = medias[
            ['Subestacao', 'Alimentador', 'MesAnoFormatado', 'Patamar', 'P_Ativa', 'P_Reativa']
        ]
        medias.columns = [
            'Subestacao', 'Alimentador', 'Mês', 'Patamar',
            'Média P_Ativa (kW)', 'Média P_Reativa (kVAr)'
        ]

        salvar_em = filedialog.asksaveasfilename(
            defaultextension=".xlsx",
            filetypes=[("Excel Files", "*.xlsx")],
            title="Salvar relatório de médias"
        )

        if salvar_em:
            medias.to_excel(salvar_em, index=False)
            self.log(f"✅ Arquivo de médias salvo em: {salvar_em}")
        else:
            self.log("❌ Operação cancelada.")

        self.label_status.config(text="Arquivo de médias gerado.")

    def gerar_relatorio_manobras(self):
        if self.df_todos.empty:
            self.log("⚠️ Nenhum dado carregado.")
            return

        self.output_text.config(state=NORMAL)
        self.output_text.delete(1.0, END)
        self.output_text.config(state=DISABLED)

        self.label_status.config(text="Gerando relatório de possíveis manobras...")
        self.analisar_manobras(self.df_todos)
        self.finalizar()

    def analisar_manobras(self, df):
        self.log("\n🔍 Analisando possíveis manobras...")

        df = df.dropna(subset=['DataValida', 'HoraValida', 'P_Ativa', 'Alimentador', 'Subestacao']).copy()

        def definir_patamar(hora_timedelta):
            total_segundos = hora_timedelta.total_seconds()
            if 60 <= total_segundos <= 21600:
                return 'Madrugada'
            elif 21660 <= total_segundos <= 43200:
                return 'Manhã'
            elif 43260 <= total_segundos <= 64800:
                return 'Tarde'
            else:
                return 'Noite'

        df['Patamar'] = df['HoraValida'].apply(definir_patamar)
        df['MesAno'] = df['DataValida'].dt.strftime('%Y-%m')

        medias = df.groupby(['Subestacao', 'Alimentador', 'MesAno', 'Patamar'])['P_Ativa'].mean().reset_index()
        medias = medias.sort_values(['Subestacao', 'Alimentador', 'MesAno', 'Patamar'])

        possiveis_manobras = []

        for (sub, alim, pat), grupo in medias.groupby(['Subestacao', 'Alimentador', 'Patamar']):
            grupo = grupo.sort_values('MesAno').reset_index(drop=True)
            for i in range(1, len(grupo)):
                mes_atual = grupo.loc[i, 'MesAno']
                mes_anterior = grupo.loc[i - 1, 'MesAno']
                media_atual = grupo.loc[i, 'P_Ativa']
                media_anterior = grupo.loc[i - 1, 'P_Ativa']

                if media_anterior == 0:
                    continue

                variacao = (media_atual - media_anterior) / media_anterior * 100

                if abs(variacao) >= 30:
                    mes_atual_fmt = pd.to_datetime(mes_atual + "-01").strftime('%b/%Y')
                    mes_anterior_fmt = pd.to_datetime(mes_anterior + "-01").strftime('%b/%Y')

                    possiveis_manobras.append({
                        'Subestacao': sub,
                        'Alimentador': alim,
                        'Patamar': pat,
                        'MesAnterior': mes_anterior_fmt,
                        'MesAtual': mes_atual_fmt,
                        'Variacao': variacao
                    })

        if possiveis_manobras:
            self.log("⚠️ Possíveis manobras detectadas:")
            for manobra in possiveis_manobras:
                direcao = "aumento" if manobra['Variacao'] > 0 else "redução"
                self.log(f" - Subestação {manobra['Subestacao']}, Alimentador {manobra['Alimentador']}, Patamar {manobra['Patamar']}: {direcao} de {abs(manobra['Variacao']):.1f}% entre {manobra['MesAnterior']} e {manobra['MesAtual']}")
        else:
            self.log("✅ Nenhuma possível manobra detectada.")

    def finalizar(self):
        self.label_status.config(text="Análise concluída.")
        self.log("\n📆 Meses detectados:")
        for mes in sorted(self.meses_encontrados):
            self.log(f" - {mes}")
        self.log(f"\n📈 Total de linhas lidas: {self.linhas_total}")


if __name__ == "__main__":
    root = Tk()
    app = ValidadorApp(root)
    root.mainloop()
