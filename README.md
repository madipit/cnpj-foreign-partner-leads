# CNPJ foreign-partner leads

Builds a B2B prospect base from **Brazil's open company registry** (Receita Federal, *Dados Abertos do CNPJ*): every active company with a partner from a chosen country, with state, city, sector, size, contact details and a suggested service fit. Python standard library only, streaming about 6 GB of zipped CSVs.

> Built as a market study at a wholesale telecom company. It uses only public data: no internal systems, no CRM data, no credentials.

## What it does

1. **Downloads** the official CNPJ files (Socios, Empresas, Estabelecimentos and lookup tables), with progress, resume and retries (`--baixar`).
2. **Filters partners** by country with a regex. The default is China, Hong Kong and Macao, and Taiwan is explicitly excluded.
3. **Joins** partners → companies → establishments, keeping active companies only.
4. **Enriches** each company:
   - sector from the main CNAE code;
   - service fit (high / medium / low) from a configurable sector table;
   - size from Receita's *porte* and share capital;
   - a likely website derived from the corporate email domain;
   - flags for free-mail and accountant addresses;
   - known multinational groups.
5. **Writes** one row per company and one per establishment as CSV, plus a multi-tab `.xlsx` if `openpyxl` is installed.

## Run it

```bash
# Try it in seconds with a fictitious mini dataset in the official layout
python make_sample_zips.py sample-zip
python cnpj_foreign_partner_leads.py --pasta sample-zip --saida resultado

# Real data (~6 GB download)
python cnpj_foreign_partner_leads.py --baixar
python cnpj_foreign_partner_leads.py --paises "CHINA|HONG KONG|MACAU"
python cnpj_foreign_partner_leads.py --paises "ALEMANHA" --incluir-inativas
```

## Results

- 1,206 active companies with Chinese partners identified in Brazil, then cross-checked against the CRM.
- Marketing used a selection of 500 for a campaign.

## Privacy

Individual entrepreneurs (*empresário individual*) are excluded by default, because their records are personal data under LGPD/GDPR. Partner names are kept only when the partner is a legal entity. The repository contains code only: no extracted data.

## Stack

Python 3.9+ (csv, zipfile, urllib, streaming parsing) · optional openpyxl · Receita Federal open data (WebDAV)

---
Built by Marcel Dias with Claude as a development copilot. I'm not a programmer: I automate business processes.
