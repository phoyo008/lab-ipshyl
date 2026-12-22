import os
import sys
import tempfile

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
if ROOT not in sys.path:
    sys.path.insert(0, ROOT)

# The app opens its database at import time; point it at a throwaway file
# before any test imports it, and keep it off real services.
_TMP_DIR = tempfile.mkdtemp(prefix='lab-ipshyl-tests-')
# Blank rather than unset: the app calls load_dotenv(), which would otherwise
# re-read real values from .env. Empty values are treated as not configured.
os.environ['DATABASE_URL'] = ''
os.environ['BREVO_API_KEY'] = ''
os.environ['DATABASE_PATH'] = os.path.join(_TMP_DIR, 'app.db')
os.environ['FLASK_ENV'] = 'development'
os.environ['APP_PASSWORD'] = 'test-password'
