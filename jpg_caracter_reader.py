import os
import re
from datetime import datetime
import pandas as pd
import easyocr
import openpyxl
from PIL import Image

# 1. Configuração do Nome do seu Ficheiro Excel
NOME_EXCEL = "registo_carregamentos.xlsx"

# 2. Inicializa o motor de leitura de imagem (EasyOCR)
print("A carregar o motor de leitura de imagem... Por favor, aguarde.")
reader = easyocr.Reader(['pt', 'en'], gpu=False)
print("Motor carregado com sucesso!\n")

def obter_data_hora_foto(caminho_imagem):
    """Extrai a data e hora reais da fotografia (Metadados)"""
    try:
        with Image.open(caminho_imagem) as img:
            exif = img.getexif()
            data_original = exif.get(36867) or exif.get(306)
            if data_original:
                dt_obj = datetime.strptime(data_original, "%Y:%m:%d %H:%M:%S")
                return dt_obj.strftime("%d/%m/%Y"), dt_obj.strftime("%H:%M")
    except:
        pass
    try:
        timestamp = os.path.getmtime(caminho_imagem)
        dt_obj = datetime.fromtimestamp(timestamp)
        return dt_obj.strftime("%d/%m/%Y"), dt_obj.strftime("%H:%M")
    except:
        return datetime.now().strftime("%d/%m/%Y"), datetime.now().strftime("%H:%M")


def converter_para_float(texto_num):
    """Converte strings numéricas com pontos ou vírgulas para float válido do Python"""
    try:
        num_limpo = texto_num.replace(',', '.')
        return float(num_limpo)
    except:
        return None


def limpar_e_formatar_decimal(texto):
    """Muda pontos por vírgulas para o Excel aceitar decimais corretamente"""
    if not texto:
        return "0"
    texto_corrigido = texto.replace('i', ',').replace('l', ',').replace(' ', '')
    numero_limpo = re.sub(r'[^\d,\.]', '', texto_corrigido)
    if not numero_limpo:
        return "0"
    return numero_limpo.replace('.', ',')


def remover_acentos_e_normalizar(texto):
    """Limpa profundamente o texto retirando acentos para blindar a busca de palavras-chave"""
    texto = texto.lower()
    texto = re.sub(r'[áàâãä]', 'a', texto)
    texto = re.sub(r'[éèêë]', 'e', texto)
    texto = re.sub(r'[íìîï]', 'i', texto)
    texto = re.sub(r'[óòôõö]', 'o', texto)
    texto = re.sub(r'[úùûü]', 'u', texto)
    texto = re.sub(r'[ç]', 'c', texto)
    return texto


def ler_imagem_e_processar(caminho_imagem):
    """Filtra dados combinando âncoras de unidades com validação lógica de intervalos contra reflexos"""
    if not os.path.exists(caminho_imagem):
        print(f"\n❌ Erro: O ficheiro '{caminho_imagem}' não foi encontrado.")
        return None

    print(f"\nA ler e analisar a imagem completa '{caminho_imagem}'...")
    resultado_ocr = reader.readtext(caminho_imagem, detail=0)
    
    texto_bruto = " ".join(resultado_ocr)
    texto_limpo = remover_acentos_e_normalizar(texto_bruto)
    
    data_foto, hora_foto = obter_data_hora_foto(caminho_imagem)
    
    # ---- IDENTIFICAÇÃO DO TEMPLATE ----
    tipo_template = "desconhecido"
    if any(x in texto_limpo for x in ["ometro", "odometr", "odomet", "ready", "km/h"]):
        tipo_template = "ecra 4"
    elif "feyree" in texto_limpo or "16a" in texto_limpo:
        tipo_template = "carregado"
    elif "procurar" in texto_limpo:
        tipo_template = "ecra 1"
    elif any(x in texto_limpo for x in ["viagem atual", "viagem a", "manutencao", "desde ultima carga", "distancia", "duracao"]):
        tipo_template = "ecra 2"

    print(f"🔍 Ecrã detetado corretamente: [{tipo_template.upper()}]")

    nome_ficheiro_puro = os.path.basename(caminho_imagem)

    # Estrutura base da linha para o Excel
    nova_linha = {
        "ficheiro": nome_ficheiro_puro,                     
        "valores recolhidos": tipo_template,               
        "data": f"{data_foto} {hora_foto}", 
        "graus": "", "voltgem": "", "amperes": "", "Potencia": "", "energia ca": "",
        "tempo carregamento hora": "", "bateria": "", "km efetuados": "", 
        "km ate ma media": "", "percentagem": "", "km da viatura": "",
        "media kw/km": "",                                 
        "percentagem a conduzir": "",                      
        "percentagem ar condicionado": "",                 
        "pneus pressao kpa": "", "pneus temp c": ""
    }

    try:
        # Relógio do Carro no topo esquerdo (ex: 15:09)
        hora_carro = re.search(r'(\d{2}[\.:]\d{2})', texto_bruto)
        if hora_carro and tipo_template in ["ecra 1", "ecra 2"]:
            nova_linha["tempo carregamento hora"] = hora_carro.group(1).replace('.', ':')

        # ---- FILTRAGEM ROBUSTA PARA CONSOLA CENTRAL (ECRÃ 1 E ECRÃ 2) ----
        if tipo_template in ["ecra 1", "ecra 2"]:
            
            # 1. Bateria Geral (ex: 52% no topo)
            bateria_match = re.search(r'(\d+)%', texto_bruto)
            valor_bateria_fixo = None
            if bateria_match:
                valor_bateria_fixo = int(bateria_match.group(1))
                nova_linha["bateria"] = f"{valor_bateria_fixo}%"

            # 2. Percentagens do Gráfico (Conduzir vs Ar Condicionado vs Outros)
            todas_pct = re.findall(r'(\d+)%', texto_bruto)
            pct_validas = [int(p) for p in todas_pct if valor_bateria_fixo and int(p) != valor_bateria_fixo]
            
            for p in pct_validas:
                if p >= 60: # Conduzir é sempre a maior fatia (ex: 93%)
                    nova_linha["percentagem a conduzir"] = f"{p}%"
                elif 0 <= p <= 11: # Ar Condicionado / Outros (ex: 0% ou 7%)
                    # Se a coluna do AC estiver vazia preenche, se não, joga para a geral de percentagens
                    if not nova_linha["percentagem ar condicionado"]:
                        nova_linha["percentagem ar condicionado"] = f"{p}%"
                    else:
                        nova_linha["percentagem"] = f"{p}%"

            # Correções automáticas adicionais caso o OCR falhe o símbolo de % no gráfico
            if not nova_linha["percentagem ar condicionado"]:
                ac_ruido = re.search(r'(?:ar|condicionado)\s*(\d+)', texto_limpo)
                if ac_ruido:
                    nova_linha["percentagem ar condicionado"] = f"{ac_ruido.group(1)}%"

            # 3. EXTRAÇÃO DE DECIMAIS BLINDADA CONTRA REFLEXOS (MÉDIA VS DISTÂNCIA)
            # Regra A: Captura por âncoras de texto diretas coladas à unidade
            km_match = re.search(r'(\d+[\.,]?\d*)\s*km\b', texto_limpo)
            # Se encontrar um KM na área central que não seja a manutenção (>5000), assume como distância
            if km_match and converter_para_float(km_match.group(1)) and converter_para_float(km_match.group(1)) < 5000:
                nova_linha["km efetuados"] = limpar_e_formatar_decimal(km_match.group(1))

            media_match = re.search(r'(\d+[\.,]?\d*)\s*(?:kwh|kw|/100)', texto_limpo)
            if media_match:
                nova_linha["media kw/km"] = limpar_e_formatar_decimal(media_match.group(1))

            # Regra B (FALLBACK): Se o reflexo apagou as unidades, distribui todos os decimais detetados por intervalos lógicos
            if not nova_linha["km efetuados"] or not nova_linha["media kw/km"]:
                todos_decimais = re.findall(r'(\d+[\.,]\d+)', texto_bruto)
                for dec in todos_decimais:
                    val_float = converter_para_float(dec)
                    if val_float is not None:
                        # Regra de negócio da Média: entre 10.0 e 25.0 (vai isolar o 12,6)
                        if 10.0 <= val_float <= 25.0 and not nova_linha["media kw/km"]:
                            nova_linha["media kw/km"] = dec.replace('.', ',')
                        # Regra de negócio da Distância: entre 50.0 e 500.0 (vai isolar o 87,8)
                        elif 50.0 <= val_float <= 500.0 and not nova_linha["km efetuados"]:
                            nova_linha["km efetuados"] = dec.replace('.', ',')

            # 4. KM até Manutenção (ex: 15399 km)
            manutencao_match = re.search(r'(?:proxima|manutencao|distancia)\s*.*?(\d{4,5})', texto_limpo)
            if manutencao_match:
                nova_linha["km ate ma media"] = manutencao_match.group(1)

            # 5. Pressão e Temperatura dos Pneus
            pressao_pneus = re.findall(r'(\d+)\s*kpa', texto_limpo)
            if pressao_pneus:
                nova_linha["pneus pressao kpa"] = " / ".join(pressao_pneus)
            temp_pneus = re.findall(r'(\d+)\s*(?:°c|c\b|ª)', texto_limpo)
            if temp_pneus:
                temps_validas = [t for t in temp_pneus if 10 <= int(t) <= 60]
                if temps_validas:
                    nova_linha["pneus temp c"] = " / ".join(temps_validas)

        # ---- LOGICA PARA O CARREGADOR FEYREE ----
        elif tipo_template == "carregado":
            graus_match = re.search(r'(\d+)\s*°?c', texto_limpo)
            nova_linha["graus"] = graus_match.group(1) if graus_match else "0"
            v_match = re.search(r'(\d{3})\s*v', texto_limpo)
            nova_linha["voltgem"] = v_match.group(1) if v_match else "0"
            kwh_match = re.search(r'(\d+[\.,]\d+)\s*(?:kwh|kw|k)', texto_limpo)
            nova_linha["energia ca"] = limpar_e_formatar_decimal(kwh_match.group(1)) if kwh_match else "0"
            
            p_match = re.findall(r'(\d+[\.,]\d+)\s*kw', texto_limpo)
            if p_match:
                nova_linha["Potencia"] = limpar_e_formatar_decimal(p_match[0])
            else:
                nova_linha["Potencia"] = "0,0"

            a_match = re.search(r'(\d+[\.,]\d+)\s*a', texto_limpo)
            if a_match:
                nova_linha["amperes"] = limpar_e_formatar_decimal(a_match.group(1))
            else:
                nova_linha["amperes"] = "0,0" if "0.0" in texto_limpo else ""
            
            texto_tempo = texto_bruto.replace(',', ':').replace('.', ':')
            tempo_match = re.search(r'(\d{2})\s*:\s*(\d{2})\s*:\s*(\d{2})', texto_tempo)
            if tempo_match:
                nova_linha["tempo carregamento hora"] = f"{tempo_match.group(1)}:{tempo_match.group(2)}:{tempo_match.group(3)}"

        # ---- LOGICA PARA O ECRÃ 4 (PAINEL DO VOLANTE) ----
        elif tipo_template == "ecra 4":
            conforto_match = re.search(r'(?:conforto)?\s*(\d+)\s*°?c', texto_limpo)
            if conforto_match:
                nova_linha["graus"] = conforto_match.group(1)

            valores_km = re.findall(r'(\b\d+)\s*km', texto_limpo)
            if valores_km:
                nova_linha["bateria"] = f"{min(valores_km, key=int)} km"

            odometro_match = re.search(r'(?:ometro|odometr|odomet|dometro)\s*.*?(\d+)[\s\.]?(\d+)\s*km', texto_limpo)
            if odometro_match:
                nova_linha["km da viatura"] = f"{odometro_match.group(1)}{odometro_match.group(2)}"

    except Exception as e:
        print(f"⚠️ Nota ao analisar dados: {e}")

    return nova_linha


def gravar_no_excel(nova_linha):
    """Grava os dados e reconstrói as hiperligações de TODAS as linhas da Coluna A"""
    if not nova_linha:
        return
        
    df_nova_linha = pd.DataFrame([nova_linha])
    
    if os.path.exists(NOME_EXCEL):
        try:
            df_existente = pd.read_excel(NOME_EXCEL)
            if "ficheiro" not in df_existente.columns:
                df_existente = pd.DataFrame(columns=df_nova_linha.columns)
            df_final = pd.concat([df_existente, df_nova_linha], ignore_index=True)
        except:
            df_final = df_nova_linha
    else:
        df_final = df_nova_linha
        
    df_final = df_final[df_nova_linha.columns]
    df_final.to_excel(NOME_EXCEL, index=False)
    
    # RECONSTRUTOR DE LINKS DA COLUNA A
    try:
        wb = openpyxl.load_workbook(NOME_EXCEL)
        ws = wb.active
        
        for row_idx in range(2, ws.max_row + 1):
            celula = ws.cell(row=row_idx, column=1)
            nome_foto = str(celula.value).strip()
            
            if nome_foto and not nome_foto.startswith("="):
                celula.hyperlink = nome_foto
                celula.font = openpyxl.styles.Font(color="0000FF", underline="single")
        
        wb.save(NOME_EXCEL)
        wb.close()
        print(f"✅ Sucesso! Dados da imagem '{nova_linha['ficheiro']}' inseridos de forma correta em '{NOME_EXCEL}'.\n")
    except Exception as e:
        print(f"⚠️ Erro ao formatar hiperlinks no Excel: {e}")


# --- CORPO PRINCIPAL INTERATIVO ---
if __name__ == "__main__":
    imagem_utilizador = input("Introduza o nome do ficheiro de imagem (ex: foto2.jpg): ").strip()
    
    if imagem_utilizador and not imagem_utilizador.lower().endswith(('.jpg', '.jpeg', '.png')):
        imagem_utilizador += ".jpg"
        
    if imagem_utilizador:
        dados_finais = ler_imagem_e_processar(imagem_utilizador)
        gravar_no_excel(dados_finais)
    else:
        print("Nenhum nome de ficheiro foi inserido.")

