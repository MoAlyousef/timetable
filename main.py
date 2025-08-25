import re
import unicodedata
import openpyxl as xl
from timetable_rows import MAPPING

WEEKS = 2
INPUT_FILE = "timetable.xlsx"

BASE_CRN = 3
BASE_SUBJECT_CODE = 4
BASE_SESSION = 5
BASE_MEMBER = 6

BLOCKS_PER_WEEK = 6
COL_MEMBER_MAP_KEY = "member"

def norm(s):
    """Normalize strings for robust comparison (trim, squeeze spaces, NFKC)."""
    if s is None:
        return None
    s = unicodedata.normalize("NFKC", str(s)).strip()
    s = re.sub(r"\s+", " ", s)
    return s

def main():
    wb = xl.load_workbook(INPUT_FILE)
    try:
        for i in range(1, WEEKS + 1):
            sheet_name = f"W{i}"
            if sheet_name not in wb.sheetnames:
                print(f"[SKIP] Sheet {sheet_name} not found.")
                continue

            if sheet_name not in MAPPING:
                print(f"[WARN] No MAPPING provided for {sheet_name}.")
                continue

            sheet = wb[sheet_name]
            col_map = MAPPING[sheet_name]

            print(f"\n=== {sheet_name} ===")

            for j in range(BLOCKS_PER_WEEK):
                crn_row  = BASE_CRN         + j * 5
                subj_row = BASE_SUBJECT_CODE + j * 5
                sess_row = BASE_SESSION     + j * 5
                mem_row  = BASE_MEMBER      + j * 5

                print(f"-- Block {j+1} (rows CRN:{crn_row}, SUBJ:{subj_row}, SESS:{sess_row}, MEMBER:{mem_row})")

                for col_letter, expected_member in col_map.items():
                    if expected_member is None:
                        continue

                    crn     = sheet[f"{col_letter}{crn_row}"].value
                    subj    = sheet[f"{col_letter}{subj_row}"].value
                    session = sheet[f"{col_letter}{sess_row}"].value
                    member  = sheet[f"{col_letter}{mem_row}"].value

                    ok = norm(member) == norm(expected_member)

                    status = "OK " if ok else "MISMATCH"
                    print(
                        f"[{status}] {col_letter}: "
                        f"CRN={crn!r}, SUBJ={subj!r}, SESS={session!r}, "
                        f"{COL_MEMBER_MAP_KEY}={member!r} (expected {expected_member!r})"
                    )
    finally:
        wb.close()

if __name__ == "__main__":
    main()