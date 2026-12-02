import sys
from pathlib import Path

# tools/ is not a package on the pytest path; import it as tools.corpus (same as tests/tools_compare)
sys.path.insert(0, str(Path(__file__).resolve().parents[2]))
