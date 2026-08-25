"""Hace importables los módulos de la raíz del proyecto (validador, reporteria,
Configuracion_parametros) sin necesidad de instalar el proyecto como paquete."""
import sys
from pathlib import Path

sys.path.insert(0, str(Path(__file__).resolve().parent.parent))
