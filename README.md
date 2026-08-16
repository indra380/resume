# M Indra Kumar — Resume

Professional 2-page **A4** DevOps resume for **M Indra Kumar** (3+ years of experience), in Indian professional format (career objective, skills table, declaration).

## Files

| File | Description |
| --- | --- |
| `M_Indra_Kumar_DevOps_Resume.doc` | Word 97–2003 document (requested format) |
| `M_Indra_Kumar_DevOps_Resume.docx` | Modern Word document |
| `M_Indra_Kumar_DevOps_Resume.pdf` | Print-ready PDF preview |
| `scripts/generate_resume.py` | Regenerates the `.docx` file |

## Profile (from existing resume PDF)

- **Name:** M Indra Kumar
- **Role:** DevOps Engineer (Junior Software Engineer – DevOps / Cloud / SRE)
- **Experience:** June 2023 – Present (3+ years)
- **Location:** Visakhapatnam, Andhra Pradesh, India
- **Mobile:** +91 7671095380
- **E-mail:** mindrakumarindra@gmail.com
- **LinkedIn:** [linkedin.com/in/indra-kumar-m-806a821b9](https://www.linkedin.com/in/indra-kumar-m-806a821b9)
- **GitHub:** [github.com/indra380](https://github.com/indra380)

## How to regenerate

```bash
pip install python-docx
python3 scripts/generate_resume.py
```

Optional conversion to `.doc` (requires LibreOffice):

```bash
soffice --headless --convert-to doc --outdir . M_Indra_Kumar_DevOps_Resume.docx
```
