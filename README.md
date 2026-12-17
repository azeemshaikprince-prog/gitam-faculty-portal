# GITAM online portal
Contains fictional sample data only. Do not commit real faculty workbooks. Obtain university authorization before uploading actual faculty data.

Deploy on Render as a Python Web Service connected to a PRIVATE GitHub repository containing these files.
- Build: `pip install -r requirements.txt`
- Start: `gunicorn --bind 0.0.0.0:$PORT --workers 1 --threads 4 --timeout 120 web:application`
- Environment variables: ADMIN_PASSWORD and VIEWER_PASSWORD (different random passwords, minimum 12 characters). Set DATA_DIR to `/opt/render/project/src/storage` if using a persistent disk at that path. Render sets PORT and RENDER_EXTERNAL_URL automatically.
- Health check: `/healthz`
- Free instance is for demos: uploads disappear on restart or redeploy. For authorized real data, attach a paid persistent disk mounted at `/opt/render/project/src/storage`, and download periodic backups.

Access the HTTPS URL, using username `admin` or `viewer` and the corresponding password. Admin can replace the shared workbook; viewers can search and download but cannot import. Both roles can access all workbook fields including contact data. Do not share with unauthorized people. This is a prototype with shared passwords, not university SSO, individual accounts, audit trails or production security review. Use university-approved hosting and access policies for actual faculty information.
