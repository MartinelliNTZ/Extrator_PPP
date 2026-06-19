import os
import json
import sys
import re
from datetime import datetime
try:
    from openpyxl import Workbook
    from openpyxl.styles import Font
    OPENPYXL_AVAILABLE = True
except ImportError:
    OPENPYXL_AVAILABLE = False


def parse_datetime_br(s):
    """Parse a Brazilian datetime string like '2026/06/16 19:09:41,00' or '2026/06/17 11:58:17'."""
    s = s.strip()
    s = s.replace(',', '.')  # replace comma decimal separator with dot for fractional seconds
    # Try with fractional seconds (%f expects 6 digits)
    for fmt in ["%Y/%m/%d %H:%M:%S.%f", "%Y/%m/%d %H:%M:%S"]:
        try:
            return datetime.strptime(s, fmt)
        except ValueError:
            continue
    raise ValueError(f"Cannot parse datetime: {s}")


def format_timedelta(td):
    """Format a timedelta as a string like '01:32:29' (HH:MM:SS)."""
    total_seconds = int(td.total_seconds())
    sign = ''
    if total_seconds < 0:
        sign = '-'
        total_seconds = -total_seconds
    hours = total_seconds // 3600
    minutes = (total_seconds % 3600) // 60
    seconds = total_seconds % 60
    return f"{sign}{hours:02d}:{minutes:02d}:{seconds:02d}"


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
            p = value.replace('-', '').split()
            if len(p) == 3:
                sign = '-' if value.startswith('-') else ''
                data["coordenadas"]["latitude"] = f"{sign}{p[0]}°{p[1]}'{p[2]}\""
            else:
                data["coordenadas"]["latitude"] = value
        elif key == 'LON':
            data["coordenadas"] = data.get("coordenadas", {})
            p = value.replace('-', '').split()
            if len(p) == 3:
                sign = '-' if value.startswith('-') else ''
                data["coordenadas"]["longitude"] = f"{sign}{p[0]}°{p[1]}'{p[2]}\""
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
            data["coordenadas"] = data.get("coordenadas", {})
            data["coordenadas"]["mc"] = int(value)
        elif key == 'MODELO':
            data["modelo_geoidal"] = value
        elif key == 'FATCOR':
            data["fator_conversao_altimetrico_m"] = float(value.replace(' m', '').replace(',', '.'))
        elif key == 'INCERT':
            data["incerteza_altimetrica_m"] = float(value.replace(' m', '').replace(',', '.'))
        elif key == 'HNOR':
            data["altitude_normal_m"] = float(value.replace(' m', '').replace(',', '.'))
    
    return data


def clean_filename(filename):
    """Remove suffixes from filename to get the clean marco name.
    Removes: .obs.pdf, .obs.txt, .pdf, .obs, .O, .26O, .26o, 26O, 26o
    """
    name = filename
    
    if name.lower().endswith('.obs.pdf'):
        name = name[:-8]
    elif name.lower().endswith('.obs.txt'):
        name = name[:-8]
    elif name.lower().endswith('.obs'):
        name = name[:-4]
    elif name.lower().endswith('.pdf'):
        name = name[:-4]
    elif name.lower().endswith('.txt'):
        name = name[:-4]
    
    if name.lower().endswith('.o'):
        name = name[:-2]
    
    name = re.sub(r'26[Oo]$', '', name)
    
    return name


def convert_lat_to_global(lat_str):
    """Convert latitude from '-15°33'54,6311"' to 'S15°33'54,6311"'"""
    if not lat_str:
        return ""
    if lat_str.startswith('-'):
        return "S" + lat_str[1:]
    return "N" + lat_str


def convert_lon_to_global(lon_str):
    """Convert longitude from '-52°55'07,2818"' to 'O52°55'07,2818"'"""
    if not lon_str:
        return ""
    if lon_str.startswith('-'):
        return "O" + lon_str[1:]
    return "L" + lon_str


def parse_coord_to_progrid(lat_global, lon_global):
    """Convert global coordinates to PROGRID format.
    
    Example:
      lat_global = "S15°33'54,6311\"", lon_global = "O52°55'07,2818\""
      returns "-15;33;54,6311;-52;55;07,2818"
    """
    def parse_part(coord_str):
        """Parse a coordinate like 'S15°33'54,6311"' into signed components."""
        if not coord_str:
            return "", "", ""
        # Determine sign
        sign = ""
        if coord_str.startswith("S") or coord_str.startswith("O"):
            sign = "-"
        # Remove prefix sign letter
        rest = coord_str[1:]  # remove S/N/O/L
        # Split by ° ' "
        rest = rest.replace('"', '')
        parts = rest.split("°")
        if len(parts) != 2:
            return "", "", ""
        degrees = parts[0]
        rest2 = parts[1].split("'")
        if len(rest2) != 2:
            return "", "", ""
        minutes = rest2[0]
        seconds = rest2[1]
        return f"{sign}{degrees}", minutes, seconds
    
    lat_deg, lat_min, lat_sec = parse_part(lat_global)
    lon_deg, lon_min, lon_sec = parse_part(lon_global)
    return f"{lat_deg};{lat_min};{lat_sec};{lon_deg};{lon_min};{lon_sec}"


def find_all_txt_files(base_dir="."):
    """Find all .obs.txt files recursively in subdirectories."""
    txt_files = []
    for root, dirs, files in os.walk(base_dir):
        for f in files:
            if f.lower().endswith('.obs.txt'):
                txt_files.append(os.path.join(root, f))
    return sorted(txt_files)


def generate_xlsx(reports, output_path):
    """Generate an XLSX spreadsheet from the reports data."""
    wb = Workbook()
    ws = wb.active
    ws.title = "Relatórios PPP"
    
    headers = [
        "Arquivo", "Marco", "Nome Limpo", "Processado em", "Início", "Fim",
        "Tempo Base (Fim - Início)", "Tempo (Fim até Processado)",
        "Modo de Operação", "Modelo Antena", "Altura Antena (m)",
        "Intervalo (s)", "Frequência", "Observação", "Órbitas", "Datum",
        "Latitude", "Longitude", "Latitude (Global)", "Longitude (Global)",
        "Altitude Geométrica (m)",
        "UTM N (m)", "UTM E (m)", "MC",
        "Sigma Lat (m)", "Sigma Lon (m)", "Sigma Alt (m)",
        "Modelo Geoidal", "Fator Conversão (m)", "Incerteza (m)",
        "Altitude Normal (m)",
        "PROGRID"
    ]
    
    ws.append(headers)
    
    bold_font = Font(bold=True)
    for cell in ws[1]:
        cell.font = bold_font
    
    for report in reports:
        coord = report.get("coordenadas", {})
        sigma = report.get("sigma_95p", {})
        
        row = [
            report.get("arquivo", ""),
            report.get("marco", ""),
            report.get("nome_limpo", ""),
            report.get("processado_em", ""),
            report.get("inicio", ""),
            report.get("fim", ""),
            report.get("tempo_base_fim_inicio", ""),
            report.get("tempo_fim_ate_processado", ""),
            report.get("modo_operacao", ""),
            report.get("modelo_antena", ""),
            report.get("altura_antena_m", ""),
            report.get("intervalo_processamento_s", ""),
            report.get("frequencia_processada", ""),
            report.get("observacao_processada", ""),
            report.get("orbitas", ""),
            report.get("datum", ""),
            coord.get("latitude", ""),
            coord.get("longitude", ""),
            coord.get("latitude_global", ""),
            coord.get("longitude_global", ""),
            coord.get("altitude_geometrica_m", ""),
            coord.get("utm_n_m", ""),
            coord.get("utm_e_m", ""),
            coord.get("mc", ""),
            sigma.get("planimetrico_lat_m", ""),
            sigma.get("planimetrico_lon_m", ""),
            sigma.get("altimetrico_m", ""),
            report.get("modelo_geoidal", ""),
            report.get("fator_conversao_altimetrico_m", ""),
            report.get("incerteza_altimetrica_m", ""),
            report.get("altitude_normal_m", ""),
            report.get("progrid", "")
        ]
        ws.append(row)
    
    for col in ws.columns:
        max_length = 0
        col_letter = col[0].column_letter
        for cell in col:
            try:
                if cell.value:
                    max_length = max(max_length, len(str(cell.value)))
            except:
                pass
        ws.column_dimensions[col_letter].width = min(max_length + 2, 45)
    
    wb.save(output_path)
    print(f"✅ XLSX gerado com sucesso: {output_path}")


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
            arquivo_pdf = rel_name.replace('.txt', '.pdf')
            data["arquivo"] = arquivo_pdf
            data["nome_limpo"] = clean_filename(arquivo_pdf)
            
            # Calculate time differences
            try:
                dt_inicio = parse_datetime_br(data.get("inicio", ""))
                dt_fim = parse_datetime_br(data.get("fim", ""))
                dt_processado = parse_datetime_br(data.get("processado_em", ""))
                
                data["tempo_base_fim_inicio"] = format_timedelta(dt_fim - dt_inicio)
                data["tempo_fim_ate_processado"] = format_timedelta(dt_processado - dt_fim)
            except Exception as e:
                print(f"  ⚠ Aviso: Não foi possível calcular tempos para {rel_name}: {e}")
                data["tempo_base_fim_inicio"] = ""
                data["tempo_fim_ate_processado"] = ""
            
            # Add Global format coordinates
            coord = data.get("coordenadas", {})
            if coord:
                coord["latitude_global"] = convert_lat_to_global(coord.get("latitude", ""))
                coord["longitude_global"] = convert_lon_to_global(coord.get("longitude", ""))
            
            # Generate PROGRID field (nome_limpo;lat_deg;lat_min;lat_sec;lon_deg;lon_min;lon_sec)
            try:
                lat_global = coord.get("latitude_global", "") if coord else ""
                lon_global = coord.get("longitude_global", "") if coord else ""
                coord_progrid = parse_coord_to_progrid(lat_global, lon_global)
                data["progrid"] = f"{data.get('nome_limpo', '')};{coord_progrid}"
            except Exception:
                data["progrid"] = ""
            
            all_reports.append(data)
        except Exception as e:
            print(f"  [ERRO] Falha ao processar {rel_name}: {e}", file=sys.stderr)
    
    # Generate JSON
    output = {
        "total_relatorios": len(all_reports),
        "relatorios": all_reports
    }
    
    json_path = os.path.join(base_dir, "relatorios_ppp.json")
    with open(json_path, 'w', encoding='utf-8') as f:
        json.dump(output, f, ensure_ascii=False, indent=2)
    
    print(f"\n✅ JSON gerado com sucesso: {json_path}")
    
    # Generate XLSX
    if OPENPYXL_AVAILABLE:
        xlsx_path = os.path.join(base_dir, "relatorios_ppp.xlsx")
        generate_xlsx(all_reports, xlsx_path)
    else:
        print("  ⚠ openpyxl não instalado. XLSX não foi gerado.")
        print("    Instale com: pip install openpyxl")
    
    # Generate CSV with PROGRID column only (no header)
    csv_path = os.path.join(base_dir, "relatorios_ppp_progrid.csv")
    with open(csv_path, 'w', encoding='utf-8') as f:
        for report in all_reports:
            progrid = report.get("progrid", "")
            f.write(progrid + "\n")
    print(f"✅ CSV PROGRID gerado com sucesso: {csv_path}")
    
    print(f"📊 Total de relatórios processados: {len(all_reports)}")


if __name__ == "__main__":
    main()