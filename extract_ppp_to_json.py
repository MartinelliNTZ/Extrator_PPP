import os
import json
import sys
try:
    from openpyxl import Workbook
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False

def parse_obs_txt(filepath):
    """Parse a .obs.txt file into a structured dictionary."""
    data = {}
    filename = os.path.basename(filepath)
    
    with open(filepath, 'r', encoding='utf-8') as f:
        lines = f.readlines()
    
    for line in lines:
        line = line.strip()
        if not line:
            continue
        
        parts = line.split(None, 1)
        if len(parts) < 2:
            continue
        
        key = parts[0]
        value = parts[1].strip()
        
        if key == 'PROCES':
            data["processado_em"] = value
        elif key == 'RINEX':
            data["arquivo_rinex"] = value
        elif key == 'MARCO':
            data["marco"] = value
        elif key == 'INICIO':
            data["inicio"] = value
        elif key == 'FIM':
            data["fim"] = value
        elif key == 'MODO':
            data["modo_operacao"] = value
        elif key == 'ANTENA':
            data["modelo_antena"] = value
        elif key == 'ALTANT':
            data["altura_antena_m"] = value.replace(' m', '').replace(',', '.')
        elif key == 'INTERV':
            data["intervalo_processamento_s"] = value.replace(',', '.')
        elif key == 'FREQ':
            data["frequencia_processada"] = value
        elif key == 'OBSERV':
            data["observacao_processada"] = value
        elif key == 'ORBITA':
            data["orbitas"] = value
        elif key == 'DATUM':
            data["datum"] = value
        elif key == 'LAT':
            data["coordenadas"] = data.get("coordenadas", {})
            parts = value.replace('-', '').split()
            if len(parts) == 3:
                sign = '-' if value.startswith('-') else ''
                data["coordenadas"]["latitude"] = f"{sign}{parts[0]}°{parts[1]}'{parts[2]}\""
            else:
                data["coordenadas"]["latitude"] = value
        elif key == 'LON':
            data["coordenadas"] = data.get("coordenadas", {})
            parts = value.replace('-', '').split()
            if len(parts) == 3:
                sign = '-' if value.startswith('-') else ''
                data["coordenadas"]["longitude"] = f"{sign}{parts[0]}°{parts[1]}'{parts[2]}\""
            else:
                data["coordenadas"]["longitude"] = value
        elif key == 'HGEO':
            data["coordenadas"] = data.get("coordenadas", {})
            data["coordenadas"]["altitude_geometrica_m"] = float(value.replace(' m', '').replace(',', '.'))
        elif key == 'SLAT':
            data["sigma_95p"] = data.get("sigma_95p", {})
            data["sigma_95p"]["planimetrico_lat_m"] = float(value.replace(' m', '').replace(',', '.'))
        elif key == 'SLON':
            data["sigma_95p"] = data.get("sigma_95p", {})
            data["sigma_95p"]["planimetrico_lon_m"] = float(value.replace(' m', '').replace(',', '.'))
        elif key == 'SHGEO':
            data["sigma_95p"] = data.get("sigma_95p", {})
            data["sigma_95p"]["altimetrico_m"] = float(value.replace(' m', '').replace(',', '.'))
        elif key == 'UTMN':
            data["coordenadas"] = data.get("coordenadas", {})
            data["coordenadas"]["utm_n_m"] = float(value.replace(' m', '').replace(',', '.'))
        elif key == 'UTME':
            data["coordenadas"] = data.get("coordenadas", {})
            data["coordenadas"]["utm_e_m"] = float(value.replace(' m', '').replace(',', '.'))
        elif key == 'MC':
            data["modelo_geoidal"] = value
        elif key == 'FATCOR':
            data["fator_conversao_altimetrico_m"] = float(value.replace(' m', '').replace(',', '.'))
        elif key == 'INCERT':
            data["incerteza_altimetrica_m"] = float(value.replace(' m', '').replace(',', '.'))
        elif key == 'HNOR':
            data["altitude_normal_m"] = float(value.replace(' m', '').replace(',', '.'))
    
    return data

def find_all_txt_files(base_dir="."):
    """Find all .obs.txt files recursively in subdirectories."""
    txt_files = []
    for root, dirs, files in os.walk(base_dir):
        for f in files:
            if f.lower().endswith('.obs.txt'):
                txt_files.append(os.path.join(root, f))
    return sorted(txt_files)

def main():
    base_dir = os.path.dirname(os.path.abspath(__file__))
    print(f"📁 Escaneando arquivos .obs.txt em: {base_dir}")
    
    txt_files = find_all_txt_files(base_dir)
    
    print(f"🔍 Encontrados {len(txt_files)} arquivos de relatórios PPP")
    
    all_reports = []
    
    for filepath in txt_files:
        rel_name = os.path.basename(filepath)
        print(f"  📄 Processando: {rel_name}")
        
        try:
            data = parse_obs_txt(filepath)
            data["arquivo"] = rel_name.replace('.txt', '.pdf')
            all_reports.append(data)
        except Exception as e:
            print(f"  [ERRO] Falha ao processar {rel_name}: {e}", file=sys.stderr)
    
    # Generate output JSON
    output = {
        "total_relatorios": len(all_reports),
        "relatorios": all_reports
    }
    
    output_path = os.path.join(base_dir, "relatorios_ppp.json")
    with open(output_path, 'w', encoding='utf-8') as f:
        json.dump(output, f, ensure_ascii=False, indent=2)
    
    print(f"\n✅ JSON gerado com sucesso: {output_path}")
    print(f"📊 Total de relatórios processados: {len(all_reports)}")

if __name__ == "__main__":
    main()