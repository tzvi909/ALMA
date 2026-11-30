# ALMA example: pancreatic cancer (24 Nov 2026)

A worked example of scanning your own question with ALMA (PubMed as of the run date, thresholds high >= 20 / medium >= 5,
"novel & reasonable" = at most 1 publication for the full hypothesis while every pair of its elements has at least 10).
Lists: `lists/kinase_inhibitors_50.txt` (the paper's 50 kinase inhibitors), `lists/pancreatic_chemo_backbones.txt`,
`lists/pancreatic_strategies.txt`, `lists/pancreatic_term.txt`.

## The PubMed expression matters

Pancreatic cancer is written as a precise expression (`lists/pancreatic_term.txt`):

    "carcinoma, pancreatic ductal"[mh] OR "pancreatic ductal adenocarcinoma"[tiab] OR "pancreatic adenocarcinoma"[tiab] OR "pancreatic cancer"[tiab] OR PDAC[tiab]

The plain words `pancreatic cancer` are mapped by PubMed to the MeSH heading *Pancreatic Neoplasms*, which includes
pancreatic neuroendocrine tumours: 169,456 papers against 83,569 for the expression.  The difference is largest for
drugs used in neuroendocrine tumours: sunitinib 479 papers with the plain words vs 73 with the expression,
everolimus 566 vs 59.  Any PubMed syntax can be used inside one list cell.

## Design A - agent x chemotherapy backbone x pancreatic cancer (67 novel & reasonable of 400)

Rows = the 50 kinase inhibitors, columns = 8 chemotherapies, comparison string = pancreatic cancer.  Finds combinations
never published for pancreatic cancer although the agent and the chemotherapy are known together, and each is known in
pancreatic cancer.  By chemotherapy: Cisplatin 16, Docetaxel 16, Irinotecan 8, Fluorouracil 7, Oxaliplatin 7, Paclitaxel 6, Capecitabine 5, Gemcitabine 2.

| hypothesis | papers (all 3) | agent+chemo | agent+PDAC | chemo+PDAC |
|---|---|---|---|---|
| Imatinib + Fluorouracil for pancreatic cancer | 0 | 113 | 58 | 3701 |
| Imatinib + Cisplatin for pancreatic cancer | 0 | 185 | 58 | 1019 |
| Imatinib + Docetaxel for pancreatic cancer | 0 | 102 | 58 | 251 |
| Trametinib + Cisplatin for pancreatic cancer | 0 | 40 | 131 | 1019 |
| Axitinib + Docetaxel for pancreatic cancer | 0 | 29 | 31 | 251 |
| Everolimus + Cisplatin for pancreatic cancer | 1 | 117 | 59 | 1019 |
| Everolimus + Docetaxel for pancreatic cancer | 1 | 63 | 59 | 251 |
| Gefitinib + Capecitabine for pancreatic cancer | 1 | 51 | 89 | 596 |
| Dasatinib + Docetaxel for pancreatic cancer | 1 | 51 | 76 | 251 |
| Lapatinib + Cisplatin for pancreatic cancer | 1 | 103 | 49 | 1019 |
| Afatinib + Cisplatin for pancreatic cancer | 1 | 109 | 40 | 1019 |
| Afatinib + Docetaxel for pancreatic cancer | 1 | 53 | 40 | 251 |
| Everolimus + Irinotecan for pancreatic cancer | 1 | 39 | 59 | 1665 |
| Everolimus + Oxaliplatin for pancreatic cancer | 1 | 35 | 59 | 1674 |
| Trametinib + Docetaxel for pancreatic cancer | 1 | 29 | 131 | 251 |

## Design B - agent x pancreatic cancer x strategy (45 novel & reasonable of 250)

Rows = the 50 kinase inhibitors, column = pancreatic cancer, comparison strings = 5 strategies (radiotherapy, nanoparticle,
immunotherapy, irreversible electroporation, photodynamic therapy).  By strategy: nanoparticle 17, radiotherapy 13, photodynamic therapy 7, immunotherapy 6, irreversible electroporation 2.

| hypothesis | papers (all 3) | agent+PDAC | agent+strategy | strategy+PDAC |
|---|---|---|---|---|
| Everolimus + immunotherapy for pancreatic cancer | 0 | 59 | 509 | 4743 |
| Lapatinib + radiotherapy for pancreatic cancer | 0 | 49 | 219 | 5435 |
| Lapatinib + nanoparticle for pancreatic cancer | 0 | 49 | 80 | 1881 |
| Palbociclib + radiotherapy for pancreatic cancer | 0 | 38 | 125 | 5435 |
| Axitinib + radiotherapy for pancreatic cancer | 0 | 31 | 71 | 5435 |
| Axitinib + nanoparticle for pancreatic cancer | 0 | 31 | 32 | 1881 |
| Crizotinib + nanoparticle for pancreatic cancer | 0 | 27 | 24 | 1881 |
| Everolimus + nanoparticle for pancreatic cancer | 1 | 59 | 59 | 1881 |
| Imatinib + nanoparticle for pancreatic cancer | 1 | 58 | 147 | 1881 |
| Palbociclib + nanoparticle for pancreatic cancer | 1 | 38 | 38 | 1881 |
| Ruxolitinib + radiotherapy for pancreatic cancer | 1 | 30 | 45 | 5435 |
| Afatinib + nanoparticle for pancreatic cancer | 1 | 40 | 22 | 1881 |
| Sorafenib + photodynamic therapy for pancreatic cancer | 0 | 113 | 59 | 294 |
| Erlotinib + photodynamic therapy for pancreatic cancer | 0 | 637 | 38 | 294 |
| Gefitinib + photodynamic therapy for pancreatic cancer | 0 | 89 | 20 | 294 |

These are literature gaps, not validated ideas: check the biology, the existing single papers and other reasons why a
combination was not tried.  Full rankings: `A_agent_x_chemo_x_pancreatic.xlsx`, `B_agent_x_pancreatic_x_strategy.xlsx`
(sheets `*_NRF`, `*_novel`, comparison matrices) and `csv/`.

## Re-run

Python:

```bash
PC="$(cat lists/pancreatic_term.txt)"
python -m alma matrix --rows lists/kinase_inhibitors_50.txt --cols lists/pancreatic_chemo_backbones.txt --var "$PC" \
    --name PC_A_agent_x_chemo --row-title "kinase inhibitor" --col-title chemotherapy --out A.xlsx --csv csv
python -m alma matrix --rows lists/kinase_inhibitors_50.txt --cols lists/pancreatic_term.txt \
    --var radiotherapy --var nanoparticle --var immunotherapy --var "irreversible electroporation" --var "photodynamic therapy" \
    --name PC_B_agent_x_strategy --out B.xlsx --csv csv
```

Excel (VBA or xlwings), Lists sheet, then **Full pipeline**: design A = List 1 `kinase_inhibitors_50`, List 2
`pancreatic_chemo_backbones`, comparison string `pancreatic_term`; design B = List 1 `kinase_inhibitors_50`, List 2
`pancreatic_term`, comparison strings `pancreatic_strategies` (all on the Library sheet).
