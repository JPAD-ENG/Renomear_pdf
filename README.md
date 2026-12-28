# Renomear_pdf
Renomeia PDFs com o padrão CPF - NOME

## Instalação

```
pip install -r Renomear_PDF-main/requirements.txt
python Renomear_PDF-main/main.py
```

## Modos

**Renomear PDFs (CPF/CNPJ - Nome):** o fluxo original. Copia cada PDF da pasta de origem
com o nome `CPF - NOME.pdf` (e a UEN, se a planilha for informada).

**Separar holerites de 13º salário:** recebe os PDFs de 13º baixados do sistema (um por
regional, com todos os contracheques) e gera um PDF por colaborador:

```
Holerite 1 parcela 13º.12345678900(2026-11).PDF
Holerite 2 parcela 13º.12345678900(2026-12).PDF
```

- Cada arquivo leva só o contracheque daquele colaborador. A metade da página com o
  contracheque de outra pessoa é apagada do arquivo, não apenas escondida.
- A parcela (1ª ou 2ª) é escolhida na tela, em Opções, por quem opera a ferramenta.
  O mês do PDF não é conferido: qualquer mês é processado (o log mostra o MÊS/ANO
  encontrado em cada PDF, só como informação).
- No nome do arquivo o mês vem da parcela escolhida: 1ª parcela = 11, 2ª parcela = 12
  (o ano vem do contracheque).
- O contracheque não traz CPF, então é obrigatório informar uma planilha
  Matrícula → CPF. As colunas são achadas pelo cabeçalho (MATRÍCULA/CADASTRO/CHAPA e CPF);
  sem cabeçalho, usa A = Matrícula e B = CPF.
- Matrículas que não estão na planilha são salvas na subpasta `SEM_CPF` com
  matrícula e nome no nome do arquivo, para corrigir a planilha e rodar de novo.
