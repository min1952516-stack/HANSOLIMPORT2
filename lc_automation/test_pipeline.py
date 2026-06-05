from lc_parser import parse_lc_file
from excel_writer import ExcelWriter
import os

print("Parsing Excel...")
parsed = parse_lc_file(r"C:\Users\Hansol\Desktop\방글라데시 LC자동화\2026020045.xlsx")
print("Parsed data:", parsed)

print("Writing Excel...")
writer = ExcelWriter("config", r"C:\Users\Hansol\Desktop\방글라데시 LC자동화\방글라데시 LC 빈양식.xls")
writer.write_output("TEST_OUTPUT.xlsx", parsed, [], None, None, None)
print("Done!")
