BillSoft client source package
==============================

Contents
- BILLSOFT.py: BillSoft application source with redesigned activation window.
- excel_db3.py: existing Excel/database helper module.
- licensing.py: existing shared licensing module; copied without changes.
- BillSoft.spec: PyInstaller onedir build specification.
- build_exe.bat: Windows build helper.

Licensing
---------
The BillSoft application configuration remains restricted to accepted_product_ids=('ALL-PRODUCTS',).
The shared licensing.py module is included unchanged. Machine binding, OTP, signature verification,
expiry checks and license ledger validation remain handled by that module.

Build on Windows 10/11
----------------------
1. Install 64-bit Python 3.13.
2. Extract this folder.
3. Double-click build_exe.bat.
4. When complete, copy the ENTIRE dist\BillSoft folder to the client PC.
5. Run dist\BillSoft\BillSoft.exe.

Important
---------
- This package intentionally excludes the development .KRISCBilldata/users.db and __pycache__.
- The application creates its data folder on first launch. Back up existing customer data before
  replacing an existing installation.
- Build and final GUI/licensing tests must be performed on Windows. This Linux environment cannot
  produce or certify the Windows EXE.
- No standalone logo file was present in the supplied ZIP. The activation header therefore uses
  a clean text-and-symbol BillSoft wordmark rather than embedding an unrelated image.
