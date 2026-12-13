"""Graduate profile report generator application package."""

import time

# When this package was (re)loaded. streamlit_app.py compares it with the files'
# modification times: Streamlit Cloud pulls new code without restarting Python,
# so modules already in memory would otherwise stay on the old version.
LOADED_AT = time.time()
