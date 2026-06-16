# Sem filtro — gera com todas as datas (comportamento de antes)
python gerar_ponto.py arquivo_afd.txt

# Apenas a partir de uma data
python gerar_ponto.py arquivo_afd.txt -i 01/06/2026

# Apenas até uma data
python gerar_ponto.py arquivo_afd.txt -f 05/06/2026

# Intervalo específico
python gerar_ponto.py arquivo_afd.txt -i 01/06/2026 -f 04/06/2026 -o ponto_semana.xlsx