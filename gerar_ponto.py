#!/usr/bin/env python3
"""
gerar_ponto.py — Converte arquivo AFD/REP-C para planilha de ponto formatada.

Uso:
    python gerar_ponto.py <arquivo_afd.txt>
    python gerar_ponto.py <arquivo_afd.txt> --output planilha.xlsx

Requisitos:
    pip install openpyxl
"""

import sys
import argparse
from datetime import datetime, date
from collections import defaultdict
from pathlib import Path

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
    from openpyxl.utils import get_column_letter
except ImportError:
    print("Dependência ausente. Execute: pip install openpyxl")
    sys.exit(1)


# ─────────────────────────────── Parser AFD ──────────────────────────────────

def parse_afd(filepath: str):
    """
    Lê arquivo AFD/REP-C e retorna:
      - company_name: str
      - cpf_to_name: dict[cpf -> nome]
      - by_cpf_date: dict[cpf -> dict[date -> list[datetime]]]
    """
    company_name = "EMPRESA"
    cpf_to_name = {}
    by_cpf_date = defaultdict(lambda: defaultdict(list))

    with open(filepath, "r", encoding="latin-1") as f:
        lines = [l.rstrip("\r\n") for l in f]

    # Tipo 1 (cabeçalho): extrai nome da empresa
    # Estrutura: 9 seq + '1' + tipo(2) + CNPJ(14) + CEI(12) + razão social(150)
    for line in lines:
        if len(line) >= 10 and line[9] == "1":
            company_name = line[39:189].strip() or company_name
            break

    # Tipo 5 (cadastro de funcionário): CPF → nome canônico
    for line in lines:
        if len(line) >= 50 and line[9] == "5":
            cpf  = line[36:47]
            name = line[47:99].strip()
            if name and name.upper() != "TESTE" and cpf not in cpf_to_name:
                cpf_to_name[cpf] = name

    # Correções de digitação: agrupa CPFs e usa o nome mais frequente
    cpf_name_freq = defaultdict(lambda: defaultdict(int))
    for line in lines:
        if len(line) >= 50 and line[9] == "5":
            cpf  = line[36:47]
            name = line[47:99].strip()
            if name and name.upper() != "TESTE":
                cpf_name_freq[cpf][name] += 1
    for cpf, freq in cpf_name_freq.items():
        cpf_to_name[cpf] = max(freq, key=freq.get)

    # Tipo 3 (marcação principal): registra batidas reais do relógio
    for line in lines:
        if len(line) >= 46 and line[9] == "3":
            cpf = line[35:46]
            try:
                dt = datetime.fromisoformat(line[10:34])
                if dt.year > 2020 and cpf in cpf_to_name:
                    by_cpf_date[cpf][dt.date()].append(dt)
            except ValueError:
                pass

    # Tipo 5 como fallback: preenche datas que não apareceram no tipo 3
    for line in lines:
        if len(line) >= 50 and line[9] == "5":
            cpf  = line[36:47]
            name = line[47:99].strip()
            if not name or name.upper() == "TESTE":
                continue
            try:
                dt = datetime.fromisoformat(line[10:34])
                if dt.year > 2020:
                    day = dt.date()
                    if day not in by_cpf_date.get(cpf, {}):
                        by_cpf_date[cpf][day].append(dt)
            except ValueError:
                pass

    return company_name, cpf_to_name, by_cpf_date


# ──────────────────────────── Gerador de planilha ────────────────────────────

DAYS_PT   = {0:"SEG", 1:"TER", 2:"QUA", 3:"QUI", 4:"SEX", 5:"SÁB", 6:"DOM"}
TODAY     = date.today()

# Paleta de cores
C_DARK    = "1F3864"
C_MED     = "2E74B5"
C_WKD_H   = "4472C4"
C_TODAY   = "375623"
C_ROW_ODD = "EBF3FB"
C_ROW_EVN = "FFFFFF"
C_WKND    = "F2F2F2"
C_NOSAI   = "FCE4D6"
C_OK_WKD  = "FFF2CC"

def fill(color): return PatternFill("solid", start_color=color, end_color=color)
def font(bold=False, color="000000", size=9, italic=False):
    return Font(name="Arial", bold=bold, color=color, size=size, italic=italic)

thin  = Side(style="thin", color="BDD7EE")
BORD  = Border(left=thin, right=thin, top=thin, bottom=thin)
C_AL  = Alignment(horizontal="center", vertical="center", wrap_text=True)
L_AL  = Alignment(horizontal="left",   vertical="center", wrap_text=False)

def style(cell, bg=None, fnt=None, align=C_AL):
    if bg:  cell.fill      = fill(bg)
    if fnt: cell.font      = fnt
    cell.alignment = align
    cell.border    = BORD


def build_xlsx(company_name, cpf_to_name, by_cpf_date, output_path,
                date_inicio=None, date_fim=None):
    # ── Filtra por intervalo de datas ──────────────────────────────────────────
    if date_inicio or date_fim:
        filtered = defaultdict(lambda: defaultdict(list))
        for cpf, days in by_cpf_date.items():
            for d, times in days.items():
                if date_inicio and d < date_inicio:
                    continue
                if date_fim and d > date_fim:
                    continue
                filtered[cpf][d] = times
        by_cpf_date = filtered

    all_dates = sorted({d for emp in by_cpf_date.values() for d in emp})
    if not all_dates:
        print("Nenhum registro encontrado no período selecionado.")
        sys.exit(1)

    # ── Ignora colaboradores sem nenhum registro no período ────────────────────
    sorted_cpfs = sorted(
        (cpf for cpf, days in by_cpf_date.items() if days),
        key=lambda c: cpf_to_name.get(c, c)
    )
    ncols = 1 + len(all_dates)

    wb = Workbook()
    ws = wb.active
    ws.title = "PONTO"

    # ── Título ────────────────────────────────────────────────────────────────
    ws.merge_cells(start_row=1, start_column=1, end_row=1, end_column=ncols)
    tc = ws.cell(1, 1,
        f"CONTROLE DE PONTO  ·  {all_dates[0].strftime('%d/%m/%Y')} a "
        f"{all_dates[-1].strftime('%d/%m/%Y')}  ·  {company_name}")
    style(tc, bg=C_DARK, fnt=font(bold=True, color="FFFFFF", size=12))
    ws.row_dimensions[1].height = 30

    # ── Cabeçalhos ────────────────────────────────────────────────────────────
    ws.row_dimensions[2].height = 18
    ws.row_dimensions[3].height = 15
    style(ws.cell(2, 1, "COLABORADOR"), C_DARK, font(bold=True, color="FFFFFF"))
    style(ws.cell(3, 1, ""),            C_MED,  font(bold=True, color="FFFFFF"))

    for ci, d in enumerate(all_dates, 2):
        wkd      = d.weekday()
        is_wkd   = wkd >= 5
        is_today = d == TODAY
        top_bg   = C_TODAY if is_today else C_DARK
        bot_bg   = C_TODAY if is_today else (C_WKD_H if is_wkd else C_MED)
        style(ws.cell(2, ci, d.strftime("%d/%m")), top_bg, font(bold=True, color="FFFFFF"))
        style(ws.cell(3, ci, DAYS_PT[wkd]),        bot_bg, font(bold=True, color="FFFFFF"))

    # ── Dados ─────────────────────────────────────────────────────────────────
    for ri, cpf in enumerate(sorted_cpfs):
        er       = ri + 4
        ws.row_dimensions[er].height = 20
        base_bg  = C_ROW_ODD if ri % 2 == 0 else C_ROW_EVN
        name     = cpf_to_name.get(cpf, f"CPF:{cpf}")

        style(ws.cell(er, 1, name), base_bg, font(bold=True, color="1F3864"), L_AL)

        for ci, d in enumerate(all_dates, 2):
            cell   = ws.cell(er, ci)
            is_wkd = d.weekday() >= 5

            if d in by_cpf_date[cpf]:
                times = sorted(by_cpf_date[cpf][d])
                ent   = times[0].strftime("%H:%M")
                sai   = (times[-1].strftime("%H:%M")
                         if len(times) > 1 and times[-1] != times[0] else None)

                if sai:
                    cell.value = f"{ent} ⟶ {sai}"
                    bg = C_OK_WKD if is_wkd else base_bg
                else:
                    cell.value = f"{ent}\n⚠ sem saída"
                    bg = C_NOSAI
                style(cell, bg, font(color="333333", size=8))
            else:
                cell.value = "—"
                style(cell, C_WKND if is_wkd else base_bg, font(color="AAAAAA", size=8))

    # ── Legenda ───────────────────────────────────────────────────────────────
    lr = len(sorted_cpfs) + 5
    ws.row_dimensions[lr].height = 13
    ws.merge_cells(start_row=lr, start_column=1, end_row=lr, end_column=ncols)
    lc = ws.cell(lr, 1,
        "🟠 Laranja = sem saída registrada   "
        "🟡 Amarelo = fim de semana trabalhado   "
        "⬜ Cinza = sem registro   "
        "🟢 Verde = dia atual")
    lc.font      = font(italic=True, color="666666", size=8)
    lc.alignment = L_AL

    # ── Larguras ──────────────────────────────────────────────────────────────
    ws.column_dimensions["A"].width = 38
    for ci in range(2, ncols + 1):
        ws.column_dimensions[get_column_letter(ci)].width = 15

    ws.freeze_panes = "B4"

    wb.save(output_path)
    return len(sorted_cpfs), len(all_dates)


# ─────────────────────────────────── Main ────────────────────────────────────

def main():
    parser = argparse.ArgumentParser(
        description="Gera planilha de ponto a partir de arquivo AFD/REP-C."
    )
    parser.add_argument("afd", help="Caminho para o arquivo AFD (.txt)")
    parser.add_argument(
        "--output", "-o",
        help="Caminho de saída do .xlsx (padrão: mesmo nome do AFD com extensão .xlsx)"
    )
    parser.add_argument(
        "--inicio", "-i",
        help="Data inicial do filtro, formato DD/MM/AAAA (ex: 01/06/2026)"
    )
    parser.add_argument(
        "--fim", "-f",
        help="Data final do filtro, formato DD/MM/AAAA (ex: 10/06/2026)"
    )
    args = parser.parse_args()

    afd_path = Path(args.afd)
    if not afd_path.exists():
        print(f"Arquivo não encontrado: {afd_path}")
        sys.exit(1)

    output_path = args.output or afd_path.with_suffix(".xlsx")

    def parse_date_arg(s, label):
        if not s:
            return None
        try:
            return datetime.strptime(s, "%d/%m/%Y").date()
        except ValueError:
            print(f"Data {label} inválida: '{s}'. Use o formato DD/MM/AAAA.")
            sys.exit(1)

    date_inicio = parse_date_arg(args.inicio, "inicial")
    date_fim    = parse_date_arg(args.fim, "final")
    if date_inicio and date_fim and date_inicio > date_fim:
        print("A data inicial não pode ser maior que a data final.")
        sys.exit(1)

    print(f"Lendo: {afd_path}")
    company, cpf_to_name, by_cpf_date = parse_afd(str(afd_path))
    print(f"Empresa detectada: {company}")
    print(f"Colaboradores encontrados: {len(cpf_to_name)}")

    if date_inicio or date_fim:
        ini = date_inicio.strftime('%d/%m/%Y') if date_inicio else "início"
        fim = date_fim.strftime('%d/%m/%Y') if date_fim else "fim"
        print(f"Filtrando período: {ini} a {fim}")

    print(f"Gerando planilha...")
    n_emp, n_dates = build_xlsx(company, cpf_to_name, by_cpf_date, str(output_path),
                                 date_inicio, date_fim)

    print(f"\n✅ Planilha gerada com sucesso!")
    print(f"   📄 Arquivo : {output_path}")
    print(f"   👷 Colaboradores: {n_emp}")
    print(f"   📅 Datas cobertas: {n_dates}")


if __name__ == "__main__":
    main()