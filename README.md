# RLT Close on Render

Upload the extracted files to the root of the empty repository. In Render,
select **New Web Service** and choose **Public Git Repository** with the
repository URL. Use the Python runtime and Free instance type.

| Setting | Value |
| --- | --- |
| Build command | `pip install -r requirements.txt` |
| Start command | `python server.py` |
| Health check path | `/api/config` |
| Environment variable | `RLT_SUPABASE_PUBLISHABLE_KEY` from project hldqoudoazrddhxmhgfr |

The public package has blank rate values. Allowlisted staff can save monthly
rates inside the app. To restore the existing defaults without committing
them, an authorized operator can add the original rates.json as a Render
Secret File named rates.json. Set PYTHON_VERSION to a supported 3.12 release
if the repository upload omitted the .python-version file.

Supabase Auth, the staff allowlist, private storage, and close records use the
existing project. The public URL opens the staff sign-in page.
