import PyPDF2
import pandas as pd
import sqlite3
import re
from typing import List, Dict, Tuple
import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill
import os

class SistemaCandidatos:
    def __init__(self, db_name='candidatos.db'):
        self.db_name = db_name
        self.conn = None
        self.criar_banco()
    
    def criar_banco(self):
        """Cria o banco de dados e a tabela de candidatos"""
        self.conn = sqlite3.connect(self.db_name)
        cursor = self.conn.cursor()
        
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS candidatos (
                inscricao TEXT PRIMARY KEY,
                nome TEXT,
                mat REAL,
                ing REAL,
                port REAL,
                eso REAL,
                cie REAL,
                orel TEXT,
                sexo TEXT,
                mo REAL,
                he INTEGER DEFAULT 0,
                ph INTEGER DEFAULT 0,
                rd REAL DEFAULT 0,
                me REAL DEFAULT 0,
                vd INTEGER DEFAULT 0
            )
        ''')
        
        cursor.execute('''
            CREATE TABLE IF NOT EXISTS vagas (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                sexo TEXT CHECK(sexo IN ('M', 'F')) NOT NULL,
                vagas INTEGER NOT NULL,
                reservadas INTEGER NOT NULL
            )
        ''')
        
        self.conn.commit()
    
    def limpar_banco(self):
        """Remove todos os dados do banco"""
        cursor = self.conn.cursor()
        cursor.execute('DELETE FROM candidatos')
        cursor.execute('DELETE FROM vagas')
        self.conn.commit()
        print("✓ Todos os dados foram removidos do banco!")
    
    def vagas(self):
        """Pergunta ao usuário e insere os dados de vagas no banco"""
        cursor = self.conn.cursor()

        print("\n=== Cadastro de vagas do concurso ===")

        # --- Masculino ---
        print("\n👉 Informações para candidatos masculinos:")
        vagas_m = int(input("Quantas vagas para candidatos MASCULINOS? "))
        reservadas_m = int(input("Quantas vagas reservadas (negros) para MASCULINOS? "))
        cursor.execute(
            "INSERT INTO vagas (sexo, vagas, reservadas) VALUES (?, ?, ?)",
            ("M", vagas_m, reservadas_m)
        )

        # --- Feminino ---
        print("\n👉 Informações para candidatos femininos:")
        vagas_f = int(input("Quantas vagas para candidatas FEMININAS? "))
        reservadas_f = int(input("Quantas vagas reservadas (negras) para FEMININAS? "))
        cursor.execute(
            "INSERT INTO vagas (sexo, vagas, reservadas) VALUES (?, ?, ?)",
            ("F", vagas_f, reservadas_f)
        )

        self.conn.commit()
        print("\n✅ Dados inseridos com sucesso!\n")
    
    def extrair_texto_pdf(self, caminho_pdf: str) -> str:
        """Extrai texto do PDF"""
        texto = ""
        with open(caminho_pdf, 'rb') as arquivo:
            leitor = PyPDF2.PdfReader(arquivo)
            for pagina in leitor.pages:
                texto += pagina.extract_text() + "\n"
        return texto
    
    def processar_notas_objetivas(self, texto: str) -> Tuple[List[Dict], List[Dict]]:
        """Processa o PDF de notas objetivas (CPACN2025-NotasPO.pdf)"""
        candidatos_m = []
        candidatos_f = []
        
        linhas = texto.split('\n')
        processando_masculino = False
        processando_feminino = False
        
        for i, linha in enumerate(linhas):
            if 'Candidatos do sexo Masculino' in linha:
                processando_masculino = True
                processando_feminino = False
                continue
            elif 'Candidatos do sexo Feminino' in linha:
                processando_masculino = False
                processando_feminino = True
                continue

            if processando_masculino == False and processando_feminino == False :
                continue
            
            # Padrão mais flexível que aceita texto sem espaços
            # Captura: Inscrição(6 dígitos-1 dígito) + Nome(letras e espaços) + 5 notas(XX,XX) + OREL(letras/números)
            padrao = r'(\d{6}-\d)([A-ZÀÁÂÃÄÅÇÈÉÊËÌÍÎÏÑÒÓÔÕÖÙÚÛÜÝ.\'\´\-\s]+?)(\d{1,2},\d{2})(\d{1,2},\d{2})(\d{1,2},\d{2})(\d{1,2},\d{2})(\d{1,2},\d{2})([A-Za-z0-9º]+)'
            match = re.match(padrao, linha.strip())
            
            if match:
                inscricao, nome, mat, ing, port, eso, cie, orel = match.groups()
                
                candidato = {
                    'inscricao': inscricao.strip(),
                    'nome': nome.strip(),
                    'mat': float(mat.replace(',', '.')),
                    'ing': float(ing.replace(',', '.')),
                    'port': float(port.replace(',', '.')),
                    'eso': float(eso.replace(',', '.')),
                    'cie': float(cie.replace(',', '.')),
                    'orel': orel.strip(),
                    'sexo': 'M' if processando_masculino else 'F'
                }
                
                # Calcula MO: ((Mat+ING) + (Port+ESO+CIE))/2
                candidato['mo'] = ((candidato['mat'] + candidato['ing']) + 
                                  (candidato['port'] + candidato['eso'] + candidato['cie'])) / 2
                
                if processando_masculino:
                    candidatos_m.append(candidato)
                elif processando_feminino:
                    candidatos_f.append(candidato)

        return candidatos_m, candidatos_f
    
    def etapa1_importar_notas(self, caminho_pdf: str):
        """Etapa 1: Importa notas objetivas do PDF inicial"""
        print("\n" + "="*60)
        print("ETAPA 1: Importando Notas Objetivas")
        print("="*60)
        
        texto = self.extrair_texto_pdf(caminho_pdf)
        candidatos_m, candidatos_f = self.processar_notas_objetivas(texto)
        
        cursor = self.conn.cursor()
        total = 0
        
        for candidato in candidatos_m + candidatos_f:
            cursor.execute('''
                INSERT OR REPLACE INTO candidatos 
                (inscricao, nome, mat, ing, port, eso, cie, orel, sexo, mo, he, ph, rd, me)
                VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 0, 0, 0, 0)
            ''', (candidato['inscricao'], candidato['nome'], candidato['mat'], 
                  candidato['ing'], candidato['port'], candidato['eso'], 
                  candidato['cie'], candidato['orel'], candidato['sexo'], candidato['mo']))
            total += 1
        
        self.conn.commit()
        print(f"✓ {len(candidatos_m)} candidatos masculinos importados")
        print(f"✓ {len(candidatos_f)} candidatos femininos importados")
        print(f"✓ Total: {total} candidatos inseridos no banco")
    
    def extrair_inscricoes_pdf(self, texto: str) -> List[str]:
        """Extrai números de inscrição de um PDF"""
        # Padrão para inscrições: XXXXXX-X
        # Aceita variações como '600144-2' e '600144 -2'
        # Como as inscrições podem estar juntas sem espaço (600144-2602459-9606254-4)
        # Precisamos usar findall para pegar todas as ocorrências
        
        inscricoes = re.findall(r'\d{6}\s*-\s*\d', texto)
        
        # Normaliza removendo espaços extras, ex: "600144 -2" → "600144-2"
        inscricoes = [re.sub(r'\s*-\s*', '-', insc) for insc in inscricoes]
        
        # Remove duplicatas mantendo a ordem
        inscricoes_unicas = []
        vistas = set()
        for insc in inscricoes:
            if insc not in vistas:
                inscricoes_unicas.append(insc)
                vistas.add(insc)
        
        return inscricoes_unicas
    
    def etapa2_processar_he(self, caminho_pdf: str):
        """Etapa 2: Processa PDF de inscrições para campo HE"""
        print("\n" + "="*60)
        print("ETAPA 2: Processando Campo HE (Heteroidentificação)")
        print("="*60)
        
        texto = self.extrair_texto_pdf(caminho_pdf)
        inscricoes = self.extrair_inscricoes_pdf(texto)
        
        cursor = self.conn.cursor()
        count = 0
        nao_encontrados = []
        
        for inscricao in inscricoes:
            cursor.execute('SELECT inscricao FROM candidatos WHERE inscricao = ?', (inscricao,))
            if cursor.fetchone():
                cursor.execute('UPDATE candidatos SET he = 1 WHERE inscricao = ?', (inscricao,))
                count += 1
            else:
                nao_encontrados.append(inscricao)
        
        self.conn.commit()
        print(f"✓ {count} candidatos marcados com HE=1")
        if nao_encontrados:
            print(f"⚠ {len(nao_encontrados)} inscrições não encontradas no banco:")
            for insc in nao_encontrados[:10]:  # Mostra apenas os 10 primeiros
                print(f"  - {insc}")
            if len(nao_encontrados) > 10:
                print(f"  ... e mais {len(nao_encontrados) - 10}")
    
    def etapa3_processar_ph(self, caminho_pdf: str):
        """Etapa 3: Processa PDF de inscrições para campo PH"""
        print("\n" + "="*60)
        print("ETAPA 3: Processando Campo PH (Procedimento de Heteroidentificação)")
        print("="*60)
        
        texto = self.extrair_texto_pdf(caminho_pdf)
        inscricoes = self.extrair_inscricoes_pdf(texto)
        
        cursor = self.conn.cursor()
        count = 0
        nao_encontrados = []
        
        for inscricao in inscricoes:
            cursor.execute('SELECT inscricao FROM candidatos WHERE inscricao = ?', (inscricao,))
            if cursor.fetchone():
                cursor.execute('UPDATE candidatos SET ph = 1 WHERE inscricao = ?', (inscricao,))
                count += 1
            else:
                nao_encontrados.append(inscricao)
        
        self.conn.commit()
        print(f"✓ {count} candidatos marcados com PH=1")
        if nao_encontrados:
            print(f"⚠ {len(nao_encontrados)} inscrições não encontradas no banco:")
            for insc in nao_encontrados[:10]:
                print(f"  - {insc}")
            if len(nao_encontrados) > 10:
                print(f"  ... e mais {len(nao_encontrados) - 10}")
    
    def processar_redacao(self, texto: str) -> Tuple[List[Dict], List[Dict]]:
        """Processa o PDF de redação"""
        redacoes_m = []
        redacoes_f = []
        
        linhas = texto.split('\n')
        processando_masculino = False
        processando_feminino = False
        
        for linha in linhas:
            if 'Sexo Masculino' in linha:
                processando_masculino = True
                processando_feminino = False
                continue
            elif 'Sexo Feminino' in linha:
                processando_masculino = False
                processando_feminino = True
                continue
            
            # Padrão mais flexível: Inscrição + Nome + RED + MO + OREL
            # Aceita texto sem espaços adequados
            padrao = r'\s*(\d{6}\s*-\s*\d)\s*([A-ZÀ-ÿ.\'\´\-\s]+?)\s*(\d\s*\d?\s*,\s*\d{1,2})\s*(\d\s*\d?\s*,\s*\d{1,2})\s*([A-Za-z0-9º]+)'
            match = re.match(padrao, linha.strip())
            
            if match:
                inscricao, nome, red, mo, orel = match.groups()

                red = re.sub(r'\s+', '', red)
                mo = re.sub(r'\s+', '', mo)
                
                redacao = {
                    'inscricao': inscricao.strip(),
                    'nome': nome.strip(),
                    'red': float(red.replace(',', '.')),
                    'mo': float(mo.replace(',', '.')),
                    'orel': orel.strip()
                }
                
                if processando_masculino:
                    redacoes_m.append(redacao)
                elif processando_feminino:
                    redacoes_f.append(redacao)
        
        return redacoes_m, redacoes_f
    
    def etapa4_processar_redacao(self, caminho_pdf: str):
        """Etapa 4: Processa PDF de redação e atualiza RD e ME"""
        print("\n" + "="*60)
        print("ETAPA 4: Processando Notas de Redação")
        print("="*60)
        
        texto = self.extrair_texto_pdf(caminho_pdf)
        redacoes_m, redacoes_f = self.processar_redacao(texto)
        
        cursor = self.conn.cursor()
        count = 0
        nao_encontrados = []
        
        for redacao in redacoes_m + redacoes_f:
            inscricao = redacao['inscricao']
            rd_valor = redacao['red']
            
            # Busca os dados do candidato para calcular ME
            cursor.execute('''
                SELECT mat, ing, port, eso, cie 
                FROM candidatos 
                WHERE inscricao = ?
            ''', (inscricao,))
            
            resultado = cursor.fetchone()
            if resultado:
                mat, ing, port, eso, cie = resultado
                # Calcula ME: (2*(Mat+ING) + 2*(Port+ESO+CIE) + RD)/5
                me_valor = (2*(mat + ing) + 2*(port + eso + cie) + rd_valor) / 5
                
                cursor.execute('''
                    UPDATE candidatos 
                    SET rd = ?, me = ? 
                    WHERE inscricao = ?
                ''', (rd_valor, me_valor, inscricao))
                count += 1
            else:
                nao_encontrados.append(inscricao)
        
        self.conn.commit()
        print(f"✓ {count} candidatos com RD e ME atualizados")
        if nao_encontrados:
            print(f"⚠ {len(nao_encontrados)} inscrições não encontradas no banco:")
            for insc in nao_encontrados[:10]:
                print(f"  - {insc}")
            if len(nao_encontrados) > 10:
                print(f"  ... e mais {len(nao_encontrados) - 10}")
    
    def etapa5_processar_vd(self, caminho_pdf: str):
        """Etapa 5: Processa PDF de inscrições para campo VD"""
        print("\n" + "="*60)
        print("ETAPA 5: Processando VD (Verificação de documentos)")
        print("="*60)
        
        texto = self.extrair_texto_pdf(caminho_pdf)
        inscricoes = self.extrair_inscricoes_pdf(texto)
        
        cursor = self.conn.cursor()
        count = 0
        nao_encontrados = []
        
        for inscricao in inscricoes:
            cursor.execute('SELECT inscricao FROM candidatos WHERE inscricao = ?', (inscricao,))
            if cursor.fetchone():
                cursor.execute('UPDATE candidatos SET vd = 1 WHERE inscricao = ?', (inscricao,))
                count += 1
            else:
                nao_encontrados.append(inscricao)
        
        self.conn.commit()
        print(f"✓ {count} candidatos marcados com VD=1")
        if nao_encontrados:
            print(f"⚠ {len(nao_encontrados)} inscrições não encontradas no banco:")
            for insc in nao_encontrados[:10]:  # Mostra apenas os 10 primeiros
                print(f"  - {insc}")
            if len(nao_encontrados) > 10:
                print(f"  ... e mais {len(nao_encontrados) - 10}")

    def etapa5_gerar_planilha(self, caminho_saida: str = 'classificacao_candidatos.xlsx'):
        """Etapa 5: Gera planilha Excel com classificação"""
        print("\n" + "="*60)
        print("ETAPA 5: Gerando Planilha Excel")
        print("="*60)
        
        cursor = self.conn.cursor()

        cursor.execute('''
            SELECT CASE WHEN COUNT(1)>0 THEN 1 ELSE 0 END as VD
            FROM candidatos
        ''')
        vd = cursor.fetchall()
        
        # Aba Geral
        cursor.execute(f'''
            SELECT inscricao, nome, mat, ing, port, eso, cie, orel, mo, ph, 
                   (mat + ing) as soma_mat_ing,
                   (port + eso + cie) as soma_port_eso_cie
            FROM candidatos
            WHERE vd = {vd[0][0]}
            ORDER BY vd DESC, mo DESC, soma_mat_ing DESC, soma_port_eso_cie DESC
        ''')
        dados_geral = cursor.fetchall()

        cursor.execute('''
            SELECT sum(vagas - reservadas) as ampla,
                   sum(reservadas) as reservadas
            FROM vagas
        ''')
        vagas_geral = cursor.fetchall()
        
        # Aba Masculino
        cursor.execute(f'''
            SELECT inscricao, nome, mat, ing, port, eso, cie, orel, mo, ph, 
                   (mat + ing) as soma_mat_ing,
                   (port + eso + cie) as soma_port_eso_cie
            FROM candidatos
            WHERE sexo = 'M' AND vd = {vd[0][0]}
            ORDER BY vd DESC, mo DESC, soma_mat_ing DESC, soma_port_eso_cie DESC
        ''')
        dados_masculino = cursor.fetchall()

        cursor.execute('''
            SELECT (vagas - reservadas) as ampla,
                   reservadas
            FROM vagas
            WHERE sexo = 'M'
        ''')
        vagas_masculino = cursor.fetchall()
        
        # Aba Feminino
        cursor.execute(f'''
            SELECT inscricao, nome, mat, ing, port, eso, cie, orel, mo, ph, 
                   (mat + ing) as soma_mat_ing,
                   (port + eso + cie) as soma_port_eso_cie
            FROM candidatos
            WHERE sexo = 'F' AND vd = {vd[0][0]}
            ORDER BY vd DESC, mo DESC, soma_mat_ing DESC, soma_port_eso_cie DESC
        ''')
        dados_feminino = cursor.fetchall()

        cursor.execute('''
            SELECT (vagas - reservadas) as ampla,
                   reservadas
            FROM vagas
            WHERE sexo = 'F'
        ''')
        vagas_feminino = cursor.fetchall()
        
        # Criar arquivo Excel
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        
        colunas = ['ORDEM', 'INSCRIÇÃO', 'NOME', 'MAT', 'ING', 'PORT', 'ESO', 'CIE', 'OREL', 'MO']
        
        # Criar abas
        for nome_aba, dados, vagas in [('Geral', dados_geral, vagas_geral), 
                                 ('Masculino', dados_masculino, vagas_masculino), 
                                 ('Feminino', dados_feminino, vagas_feminino)]:
            ws = wb.create_sheet(nome_aba)
            
            # Cabeçalho
            ws.append(colunas)
            for cell in ws[1]:
                cell.font = Font(bold=True, size=11)
                cell.alignment = Alignment(horizontal='center', vertical='center')
                cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
                cell.font = Font(bold=True, size=11, color="FFFFFF")

            cota = 0
            # Dados
            for idx, linha in enumerate(dados, start=1):
                ws.append([
                    idx,                # ORDEM
                    linha[0],           # INSCRIÇÃO
                    linha[1],           # NOME
                    linha[2],           # MAT
                    linha[3],           # ING
                    linha[4],           # PORT
                    linha[5],           # ESO
                    linha[6],           # CIE
                    linha[7],           # OREL
                    round(linha[8], 2)  # MO
                ])
                if len(vagas)>0:
                    if idx <= vagas[0][0]:
                        for cell in ws[1+idx]:
                            cell.fill = PatternFill(start_color="14FFFA", end_color="14FFFA", fill_type="solid")
                    if idx > vagas[0][0] and cota < vagas[0][1]:
                        if linha[9] == 1:
                            cota = cota+1
                            for cell in ws[1+idx]:
                                cell.fill = PatternFill(start_color="FFFE91", end_color="FFFE91", fill_type="solid")

            
            # Ajustar largura das colunas
            ws.column_dimensions['A'].width = 8
            ws.column_dimensions['B'].width = 15
            ws.column_dimensions['C'].width = 40
            ws.column_dimensions['D'].width = 8
            ws.column_dimensions['E'].width = 8
            ws.column_dimensions['F'].width = 8
            ws.column_dimensions['G'].width = 8
            ws.column_dimensions['H'].width = 8
            ws.column_dimensions['I'].width = 12
            ws.column_dimensions['J'].width = 10
        
        wb.save(caminho_saida)
        print(f"✓ Planilha Excel gerada: {caminho_saida}")
        print(f"  - Aba Geral: {len(dados_geral)} candidatos")
        print(f"  - Aba Masculino: {len(dados_masculino)} candidatos")
        print(f"  - Aba Feminino: {len(dados_feminino)} candidatos")

    def etapa6_gerar_planilha(self, caminho_saida: str = 'classificacao_candidatos.xlsx'):
        """Etapa 5: Gera planilha Excel com classificação de Redação"""
        print("\n" + "="*60)
        print("ETAPA 6: Gerando Planilha Excel")
        print("="*60)
        
        cursor = self.conn.cursor()

        cursor.execute('''
            SELECT CASE WHEN COUNT(1)>0 THEN 1 ELSE 0 END as VD
            FROM candidatos
        ''')
        vd = cursor.fetchall()
        
        # Aba Geral
        cursor.execute(f'''
            SELECT inscricao, nome, mat, ing, port, eso, cie, orel, mo, rd, me, ph,
                   (mat + ing) as soma_mat_ing,
                   (port + eso + cie) as soma_port_eso_cie
            FROM candidatos
            WHERE rd <> 0 AND vd = {vd[0][0]}
            ORDER BY vd DESC, me DESC, soma_mat_ing DESC, soma_port_eso_cie DESC
        ''')
        dados_geral = cursor.fetchall()

        cursor.execute('''
            SELECT sum(vagas - reservadas) as ampla,
                   sum(reservadas) as reservadas
            FROM vagas
        ''')
        vagas_geral = cursor.fetchall()
        
        # Aba Masculino
        cursor.execute(f'''
            SELECT inscricao, nome, mat, ing, port, eso, cie, orel, mo, rd, me, ph,
                   (mat + ing) as soma_mat_ing,
                   (port + eso + cie) as soma_port_eso_cie
            FROM candidatos
            WHERE sexo = 'M' AND rd <> 0 AND vd = {vd[0][0]}
            ORDER BY vd DESC, me DESC, soma_mat_ing DESC, soma_port_eso_cie DESC
        ''')
        dados_masculino = cursor.fetchall()

        cursor.execute('''
            SELECT (vagas - reservadas) as ampla,
                   reservadas
            FROM vagas
            WHERE sexo = 'M'
        ''')
        vagas_masculino = cursor.fetchall()
        
        # Aba Feminino
        cursor.execute(f'''
            SELECT inscricao, nome, mat, ing, port, eso, cie, orel, mo, rd, me, ph,
                   (mat + ing) as soma_mat_ing,
                   (port + eso + cie) as soma_port_eso_cie
            FROM candidatos
            WHERE sexo = 'F' AND rd <> 0 AND vd = {vd[0][0]}
            ORDER BY vd DESC, me DESC, soma_mat_ing DESC, soma_port_eso_cie DESC
        ''')
        dados_feminino = cursor.fetchall()

        cursor.execute('''
            SELECT (vagas - reservadas) as ampla,
                   reservadas
            FROM vagas
            WHERE sexo = 'F'
        ''')
        vagas_feminino = cursor.fetchall()
        
        # Criar arquivo Excel
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        
        colunas = ['ORDEM', 'INSCRIÇÃO', 'NOME', 'MAT', 'ING', 'PORT', 'ESO', 'CIE', 'OREL', 'MO', 'RD', 'ME']
        
        # Criar abas
        for nome_aba, dados, vagas in [('Geral', dados_geral, vagas_geral), 
                                 ('Masculino', dados_masculino, vagas_masculino), 
                                 ('Feminino', dados_feminino, vagas_feminino)]:
            ws = wb.create_sheet(nome_aba)
            
            # Cabeçalho
            ws.append(colunas)
            for cell in ws[1]:
                cell.font = Font(bold=True, size=11)
                cell.alignment = Alignment(horizontal='center', vertical='center')
                cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
                cell.font = Font(bold=True, size=11, color="FFFFFF")

            cota = 0
            # Dados
            for idx, linha in enumerate(dados, start=1):
                ws.append([
                    idx,                # ORDEM
                    linha[0],           # INSCRIÇÃO
                    linha[1],           # NOME
                    linha[2],           # MAT
                    linha[3],           # ING
                    linha[4],           # PORT
                    linha[5],           # ESO
                    linha[6],           # CIE
                    linha[7],           # OREL
                    round(linha[8], 2), # MO
                    linha[9],           # RD
                    round(linha[10], 2) # ME
                ])
                if len(vagas)>0:
                    if idx <= vagas[0][0]:
                        for cell in ws[1+idx]:
                            cell.fill = PatternFill(start_color="14FFFA", end_color="14FFFA", fill_type="solid")
                    if idx > vagas[0][0] and cota < vagas[0][1]:
                        if linha[11] == 1:
                            cota = cota+1
                            for cell in ws[1+idx]:
                                cell.fill = PatternFill(start_color="FFFE91", end_color="FFFE91", fill_type="solid")
            
            # Ajustar largura das colunas
            ws.column_dimensions['A'].width = 8
            ws.column_dimensions['B'].width = 15
            ws.column_dimensions['C'].width = 40
            ws.column_dimensions['D'].width = 8
            ws.column_dimensions['E'].width = 8
            ws.column_dimensions['F'].width = 8
            ws.column_dimensions['G'].width = 8
            ws.column_dimensions['H'].width = 8
            ws.column_dimensions['I'].width = 12
            ws.column_dimensions['J'].width = 10
            ws.column_dimensions['K'].width = 8
            ws.column_dimensions['L'].width = 10
        
        wb.save(caminho_saida)
        print(f"✓ Planilha Excel gerada: {caminho_saida}")
        print(f"  - Aba Geral: {len(dados_geral)} candidatos")
        print(f"  - Aba Masculino: {len(dados_masculino)} candidatos")
        print(f"  - Aba Feminino: {len(dados_feminino)} candidatos")

    def pega_candidatos(self, sexo):
        cursor = self.conn.cursor()

        cursor.execute('''
            SELECT CASE WHEN COUNT(1)>0 THEN 1 ELSE 0 END as VD
            FROM candidatos
        ''')
        vd = cursor.fetchall()

        query_limites = f"""
        SELECT (vagas - reservadas), reservadas
        FROM vagas
        WHERE sexo = '{sexo}';
        """

        try:
            cursor.execute(query_limites)
            limite_ampla, limite_reservada = cursor.fetchone()

            # O LIMIT deve ser um número inteiro.
            limite_ampla = int(limite_ampla)
            limite_reservada = int(limite_reservada)

        except Exception as e:
            print(f"Erro ao obter limites de vagas: {e}")
            # Defina limites seguros ou encerre a operação
            limite_ampla = 0
            limite_reservada = 0
        query_candidatos_selecionados = f"""
        WITH VencedoresAmpla AS (
            SELECT
                inscricao
            FROM candidatos
            WHERE sexo = '{sexo}' AND rd <> 0 AND vd = {vd[0][0]}
            ORDER BY me DESC, (mat + ing) DESC, (port + eso + cie) DESC
            LIMIT {limite_ampla}
        ),
        SelecionadosAmpla AS (
            SELECT
                c.inscricao, orel, nome, mat, ing, port, eso, cie, mo, rd, me
            FROM candidatos c
            JOIN VencedoresAmpla va ON c.inscricao = va.inscricao
        ),
        CandidatosReservadosElegiveis AS (
            SELECT
                inscricao, orel, nome, mat, ing, port, eso, cie, mo, rd, me
            FROM candidatos
            WHERE
                sexo = '{sexo}' AND rd <> 0 AND PH = 1 AND vd = {vd[0][0]}
                AND inscricao NOT IN (SELECT inscricao FROM VencedoresAmpla)
        ),
        SelecionadosReservada AS (
            -- 4. Seleciona os TOP {limite_reservada} da lista de elegíveis restantes
            SELECT
                *
            FROM CandidatosReservadosElegiveis
            ORDER BY me DESC, (mat + ing) DESC, (port + eso + cie) DESC
            LIMIT {limite_reservada}
        )
        SELECT inscricao, orel, nome, mat, ing, port, eso, cie, mo, rd, me FROM SelecionadosAmpla
        UNION ALL
        SELECT inscricao, orel, nome, mat, ing, port, eso, cie, mo, rd, me FROM SelecionadosReservada
        ORDER BY inscricao;
        """
        cursor.execute(query_candidatos_selecionados)
        candidatos_selecionados = cursor.fetchall()
        # Cria uma lista de inscrições dos selecionados para exclusão na próxima query
        inscricoes_selecionadas = [row[0] for row in candidatos_selecionados]
        # Formata a lista para ser usada na cláusula NOT IN do SQL
        inscricoes_str = "','".join(map(str, inscricoes_selecionadas))
        if not inscricoes_str:
            inscricoes_str = 'NULL'
        else:
            inscricoes_str = f"'{inscricoes_str}'"
        query_reserva = f"""
        SELECT
            inscricao, orel, nome, mat, ing, port, eso, cie, mo, rd, me,
            (mat + ing) AS soma_mat_ing,
            (port + eso + cie) AS soma_port_eso_cie
        FROM candidatos
        WHERE
            sexo = '{sexo}'
            AND rd <> 0 AND vd = {vd[0][0]}
            AND inscricao NOT IN ({inscricoes_str})
        ORDER BY me DESC, soma_mat_ing DESC, soma_port_eso_cie DESC;
        """
        # Executa a query da lista de espera
        cursor.execute(query_reserva)
        candidatos_reserva = cursor.fetchall()

        # Cria a lista final começando com o primeiro resultado
        dados = list(candidatos_selecionados) 

        # Adiciona o segundo resultado ao final da lista, mantendo a ordem
        dados.extend(candidatos_reserva)

        return dados
    
    def etapa7_gerar_planilha(self, caminho_saida: str = 'classificacao_candidatos.xlsx'):
        
        dados_masculino = self.pega_candidatos('M')
        dados_feminino = self.pega_candidatos('F')

        # Criar arquivo Excel
        wb = openpyxl.Workbook()
        wb.remove(wb.active)
        
        colunas = ['ORDEM', 'INSCRIÇÃO', 'NOME', 'OREL', 'MAT', 'ING', 'PORT', 'ESO', 'CIE', 'MO', 'RD', 'ME']
        
        # Criar abas
        for nome_aba, dados, in [('Masculino', dados_masculino), ('Feminino', dados_feminino)]:
            ws = wb.create_sheet(nome_aba)
            
            # Cabeçalho
            ws.append(colunas)
            for cell in ws[1]:
                cell.font = Font(bold=True, size=11)
                cell.alignment = Alignment(horizontal='center', vertical='center')
                cell.fill = PatternFill(start_color="366092", end_color="366092", fill_type="solid")
                cell.font = Font(bold=True, size=11, color="FFFFFF")

            # Dados
            for idx, linha in enumerate(dados, start=1):
                ws.append([
                    idx,                # ORDEM
                    linha[0],           # INSCRIÇÃO
                    linha[2],           # NOME
                    linha[1],           # OREL
                    linha[3],           # MAT
                    linha[4],           # ING
                    linha[5],           # PORT
                    linha[6],           # ESO
                    linha[7],           # CIE
                    round(linha[8], 2), # MO
                    linha[9],           # RD
                    round(linha[10], 2) # ME
                ])
            
            # Ajustar largura das colunas
            ws.column_dimensions['A'].width = 8
            ws.column_dimensions['B'].width = 15
            ws.column_dimensions['C'].width = 40
            ws.column_dimensions['D'].width = 12
            ws.column_dimensions['E'].width = 8
            ws.column_dimensions['F'].width = 8
            ws.column_dimensions['G'].width = 8
            ws.column_dimensions['H'].width = 8
            ws.column_dimensions['I'].width = 8
            ws.column_dimensions['J'].width = 10
            ws.column_dimensions['K'].width = 8
            ws.column_dimensions['L'].width = 10
        
        wb.save(caminho_saida)
        print(f"✓ Planilha Excel gerada: {caminho_saida}")
        print(f"  - Aba Masculino: {len(dados_masculino)} candidatos")
        print(f"  - Aba Feminino: {len(dados_feminino)} candidatos")

    def visualizar_dados(self):
        """Visualiza resumo dos dados no banco"""
        print("\n" + "="*60)
        print("RESUMO DOS DADOS NO BANCO")
        print("="*60)
        
        cursor = self.conn.cursor()
        
        # Total de candidatos
        cursor.execute('SELECT COUNT(*) FROM candidatos')
        total = cursor.fetchone()[0]
        
        # Por sexo
        cursor.execute('SELECT sexo, COUNT(*) FROM candidatos GROUP BY sexo')
        por_sexo = cursor.fetchall()
        
        # Com HE=1
        cursor.execute('SELECT COUNT(*) FROM candidatos WHERE he = 1')
        com_he = cursor.fetchone()[0]
        
        # Com PH=1
        cursor.execute('SELECT COUNT(*) FROM candidatos WHERE ph = 1')
        com_ph = cursor.fetchone()[0]
        
        # Com redação
        cursor.execute('SELECT COUNT(*) FROM candidatos WHERE rd > 0')
        com_red = cursor.fetchone()[0]

        # Com redação
        cursor.execute('SELECT COUNT(*) FROM candidatos WHERE vd = 1')
        com_vd = cursor.fetchone()[0]
        
        print(f"Total de candidatos: {total}")
        print(f"\nPor sexo:")
        for sexo, qtd in por_sexo:
            print(f"  {sexo}: {qtd}")
        print(f"\nCandidatos com HE=1: {com_he}")
        print(f"Candidatos com PH=1: {com_ph}")
        print(f"Candidatos com nota de redação: {com_red}")
        print(f"Candidatos aptos na verificação de documentação: {com_vd}")
        print("="*60)
    
    def fechar(self):
        """Fecha a conexão com o banco de dados"""
        if self.conn:
            self.conn.close()

def menu():
    """Exibe menu de opções"""
    print("\n" + "="*60)
    print("SISTEMA DE PROCESSAMENTO DE CANDIDATOS - CPACN/2025")
    print("="*60)
    print("\nEscolha uma opção:")
    print("1 - Importar Notas Objetivas (Etapa 1)")
    print("2 - Processar Campo HE - Heteroidentificação (Etapa 2)")
    print("3 - Processar Campo PH - Procedimento (Etapa 3)")
    print("4 - Processar Notas de Redação (Etapa 4)")
    print("5 - Gerar Planilha Excel PO (Etapa 5)")
    print("6 - Gerar Planilha Excel ME (Etapa 6)")
    print("7 - Gerar Planilha Excel Resultado")
    print("8 - Visualizar Dados do Banco")
    print("9 - Processar Resultado VD")
    print("V - Configurar vagas")
    print("C - Limpar Banco de Dados (ATENÇÃO: Remove todos os dados!)")
    print("0 - Sair")
    print("="*60)


def main():
    sistema = SistemaCandidatos()
    
    try:
        while True:
            menu()
            opcao = input("\nDigite a opção desejada: ").strip()
            
            if opcao == '0':
                print("\nEncerrando sistema...")
                break
            
            elif opcao == '1':
                caminho = input("\nDigite o caminho do PDF de notas objetivas: ").strip()
                if os.path.exists(caminho):
                    sistema.etapa1_importar_notas(caminho)
                else:
                    print("❌ Arquivo não encontrado!")
            
            elif opcao == '2':
                caminho = input("\nDigite o caminho do PDF de inscrições HE: ").strip()
                if os.path.exists(caminho):
                    sistema.etapa2_processar_he(caminho)
                else:
                    print("❌ Arquivo não encontrado!")
            
            elif opcao == '3':
                caminho = input("\nDigite o caminho do PDF de inscrições PH: ").strip()
                if os.path.exists(caminho):
                    sistema.etapa3_processar_ph(caminho)
                else:
                    print("❌ Arquivo não encontrado!")
            
            elif opcao == '4':
                caminho = input("\nDigite o caminho do PDF de redação: ").strip()
                if os.path.exists(caminho):
                    sistema.etapa4_processar_redacao(caminho)
                else:
                    print("❌ Arquivo não encontrado!")
            
            elif opcao == '5':
                caminho_saida = input("\nDigite o nome do arquivo Excel (ou Enter para 'classificacao_candidatos.xlsx'): ").strip()
                if not caminho_saida:
                    caminho_saida = 'classificacao_candidatos.xlsx'
                sistema.etapa5_gerar_planilha(caminho_saida)

            elif opcao == '6':
                caminho_saida = input("\nDigite o nome do arquivo Excel (ou Enter para 'classificacao_candidatos.xlsx'): ").strip()
                if not caminho_saida:
                    caminho_saida = 'classificacao_candidatos.xlsx'
                sistema.etapa6_gerar_planilha(caminho_saida)

            elif opcao == '7':
                caminho_saida = input("\nDigite o nome do arquivo Excel (ou Enter para 'classificacao_candidatos.xlsx'): ").strip()
                if not caminho_saida:
                    caminho_saida = 'classificacao_candidatos.xlsx'
                sistema.etapa7_gerar_planilha(caminho_saida)
            
            elif opcao == '8':
                sistema.visualizar_dados()
            
            elif opcao == '9':
                caminho = input("\nDigite o caminho do PDF de redação: ").strip()
                if os.path.exists(caminho):
                    sistema.etapa5_processar_vd(caminho)
                else:
                    print("❌ Arquivo não encontrado!")

            elif opcao == 'V':
                sistema.vagas()
            
            elif opcao == 'C':
                confirma = input("\n⚠️  ATENÇÃO: Todos os dados serão removidos! Confirma? (S/N): ").strip().upper()
                if confirma == 'S':
                    sistema.limpar_banco()
                else:
                    print("Operação cancelada.")

            else:
                print("❌ Opção inválida!")
            
            input("\nPressione Enter para continuar...")
    
    except KeyboardInterrupt:
        print("\n\nOperação cancelada pelo usuário.")
    except Exception as e:
        print(f"\n❌ Erro: {str(e)}")
        import traceback
        traceback.print_exc()
    finally:
        sistema.fechar()


if __name__ == "__main__":
    main()