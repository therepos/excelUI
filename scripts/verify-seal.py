"""
Purpose: Confirm a built add-in's VBA project was dead-sealed by vbaseal.py,
         i.e. the protection fields were blanked to the "00" stubs.
Usage:   python verify-seal.py <xlam|dotm|ppam>
Exits non-zero if the file is not sealed. Plain byte check, no decoding.
Note:    Dependency of ci-excelUI.yml / ci-excelEY.yml.
"""

import sys
import zipfile


def main():
    if len(sys.argv) != 2:
        print(__doc__)
        sys.exit(2)
    path = sys.argv[1]
    with zipfile.ZipFile(path) as z:
        binp = next((n for n in z.namelist() if n.endswith("vbaProject.bin")), None)
        if not binp:
            print(f"{path}: no vbaProject.bin found")
            sys.exit(1)
        data = z.read(binp)
    sealed = all(tok in data for tok in (b'CMG="00"', b'DPB="00"', b'GC="00"'))
    print(f"{path}: sealed={sealed}")
    sys.exit(0 if sealed else 1)


if __name__ == "__main__":
    main()
