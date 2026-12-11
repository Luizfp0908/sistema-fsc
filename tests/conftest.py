import sys
from pathlib import Path

# os módulos do sistema ficam em sistema_fsc/ (rodam como scripts soltos no PC do Luiz)
sys.path.insert(0, str(Path(__file__).resolve().parents[1] / "sistema_fsc"))
