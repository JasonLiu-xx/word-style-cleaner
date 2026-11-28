$ErrorActionPreference = "Stop"

python -m PyInstaller --clean --noconfirm --distpath backend-dist --workpath backend-build backend.spec
