from agent.planner import _extract_sheet_name

cases = [
    "create a sheet named'Abdullah' and add 3 cells Ali, Ahmad, Bilal",
    "write on sheet Sales: A1=1; A2=2",
    "add data to the 'Summary' sheet: A1=Hello",
    "create sheet \"Ops\" and write cells John,Jane",
    "insert a sheet called Finance and write A1=10",
]

for c in cases:
    print(c, '=>', _extract_sheet_name(c))
