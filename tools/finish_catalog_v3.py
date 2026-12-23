"""Final integration guards for the v3 release; no PDF detection changes."""
from pathlib import Path
from install_catalog_v3 import patch


def main():
    patch('etch_db.py', '                self.rows[pid].setdefault(name, row["value"])', '                if self.rows[pid].get(name) in (None, ""):\n                    self.rows[pid][name] = row["value"]')
    patch('.github/workflows/build-windows.yml', '      - name: Build exe\n', '      - name: Test manufacturer compatibility catalogue\n        run: python -m unittest discover -s tests -p "test_catalog_v3.py" -v\n\n      - name: Build exe\n')
    patch('.github/workflows/build-windows.yml', '-Pattern "MXR"', '-Pattern "MXR|V3_"')
    print('v3 integration guards applied')


if __name__ == '__main__':
    main()
