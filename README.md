# Apollo Financial Ops Platform

Three financial-ops workflows wrapped in a single Streamlit app:

1. **📊 Dashboard Builder** — upload any Excel, pick fields, render Apollo-branded charts
2. **📑 PCAP Tie-Out** — Citco PDFs → recon workbook (wraps `pcap-recon` skill)
3. **📝 Investor Letter** — Marketing Support xlsx → updated letter (wraps `navigator-il-update` skill)

---

## Quick start (local dev)

```bash
# 1. Clone / unzip into a folder
cd apollo_finops_app

# 2. Create a venv and install
python -m venv .venv
source .venv/bin/activate          # macOS/Linux
# .venv\Scripts\activate           # Windows
pip install -r requirements.txt

# 3. Wire your skills (see "Connecting skills" below)
mkdir -p skills_local/pcap-recon
cp -r /path/to/pcap-recon/scripts skills_local/pcap-recon/
cp -r /path/to/pcap-recon/references skills_local/pcap-recon/

# 4. Run
streamlit run app.py
```

App opens at `http://localhost:8501`.

---

## Project structure

```
apollo_finops_app/
├── app.py                              # entry — landing page
├── pages/
│   ├── 1_📊_Dashboard_Builder.py      # live, no backend required
│   ├── 2_📑_PCAP_Recon.py             # wraps pcap-recon skill
│   └── 3_📝_Investor_Letter.py        # wraps navigator-il-update
├── lib/
│   ├── apollo_theme.py                # brand tokens + CSS
│   ├── pcap_runner.py                 # adapter → pcap-recon scripts
│   └── il_runner.py                   # adapter → IL update logic
├── skills_local/                      # ← drop your skill files here
│   └── pcap-recon/
│       ├── scripts/
│       └── references/
├── .streamlit/config.toml             # Apollo Green theme
└── requirements.txt
```

---

## Connecting skills

The two backend modules expect skill files at `skills_local/<skill-name>/`.
This is intentional — keeps the skills decoupled from the app so they
update independently.

### pcap-recon

Copy `scripts/` and `references/` from `/mnt/skills/user/pcap-recon/`
into `skills_local/pcap-recon/`. The runner imports:
- `extract_pdf.py` → `extract_pdf_data(pdf_path)`
- `build_citco_extract.py`, `build_recon.py`, `build_tieout.py`,
  `copy_tab.py` (orchestrator finishes wiring at the `# Hook point`
  comment in `lib/pcap_runner.py`).

### navigator-il-update

The IL skill is reference-driven, not script-driven. The starter
mapping in `lib/il_runner.py` covers Headline NAV, IRR, MOIC, DPI,
called/distributed, fleet metrics. Extend `extract_data_points()` and
`build_replacements()` with the full mapping from
`references/field-mapping.md`.

---

## Deployment options

### A. Internal Linux VM (simplest)

```bash
# On an Apollo-internal VM
git clone <your-repo> /opt/apollo_finops
cd /opt/apollo_finops
python3 -m venv .venv && source .venv/bin/activate
pip install -r requirements.txt

# Run as a systemd service
sudo tee /etc/systemd/system/apollo-finops.service <<EOF
[Unit]
Description=Apollo Financial Ops Platform
After=network.target

[Service]
WorkingDirectory=/opt/apollo_finops
ExecStart=/opt/apollo_finops/.venv/bin/streamlit run app.py \\
    --server.port=8501 --server.address=0.0.0.0
Restart=on-failure
User=apollo

[Install]
WantedBy=multi-user.target
EOF

sudo systemctl enable --now apollo-finops
```

Front with nginx for TLS + Apollo SSO.

### B. Azure App Service (matches Apollo's MS365 footprint)

```bash
# Create app
az webapp up --runtime PYTHON:3.11 --name apollo-finops \
  --resource-group rg-finops --sku P1V3

# Set startup command
az webapp config set --resource-group rg-finops --name apollo-finops \
  --startup-file "python -m streamlit run app.py --server.port 8000 --server.address 0.0.0.0"
```

Add Azure AD auth via App Service Authentication for SSO.

### C. Streamlit Community Cloud (demo only — DO NOT use for real LP data)

For proof-of-concept demos with synthetic data only. Apollo data must
stay on Apollo infrastructure.

---

## Brand compliance

All outputs use Apollo brand tokens via `lib/apollo_theme.py`:

- Apollo Green `#007B63` (primary), Light Ecru `#FEF8F3` (background)
- Segoe UI typography (Office fallback for Graphik)
- 14-color data-viz palette in fixed sequence
- LIGHT_ECRU alternating rows, Coral `#F67A6D` for negative-trend only

To change a brand token, edit `lib/apollo_theme.py`. CSS injection
applies globally across all pages.

---

## Roadmap

- [ ] Wire SSO via msal + Azure AD
- [ ] Add Save Dashboard → SharePoint as an Apollo-templated PDF
- [ ] PCAP: live break re-run after editing the workpaper inline
- [ ] IL: full 100+ field mapping per the skill reference
- [ ] Audit log of every run (who, when, which inputs, output hash)
- [ ] Add `Apollo Navigator I (Offshore)` mirror flow

---

*v0.1 prototype · contact: ammehta@apollo.com*
