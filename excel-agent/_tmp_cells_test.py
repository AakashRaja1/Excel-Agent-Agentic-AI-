from agent.planner import _compute_cells_from_prompt

cases = [
    "Column B starting at B2 values: Ali, Ahmad, Bilal",
    "Row 5 starting at C5 values: 10,20,30",
    "A1:C2 values: a,b,c,d,e,f",
    "starting at D3 add 3 cells one, two, three",
    "write cells x,y,z",
]

for c in cases:
    print(c, '=>', _compute_cells_from_prompt(c))
