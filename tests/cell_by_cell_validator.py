import openpyxl

wb_ref = openpyxl.load_workbook('ProgrammingforProblemSolving-1.xlsx', data_only=False)
wb_gen = openpyxl.load_workbook('ProgrammingforProblemSolving_Corrected.xlsx', data_only=False)
wb_ref_val = openpyxl.load_workbook('ProgrammingforProblemSolving-1.xlsx', data_only=True)
wb_gen_val = openpyxl.load_workbook('ProgrammingforProblemSolving_Corrected.xlsx', data_only=True)

for sheet_name in ['1', 'Attainment of CO']:
    ws_ref = wb_ref[sheet_name]
    ws_gen = wb_gen[sheet_name]
    ws_ref_val = wb_ref_val[sheet_name]
    ws_gen_val = wb_gen_val[sheet_name]
    
    print(f"\n==========================================")
    print(f"=== Auditing Sheet: {sheet_name} ===")
    print(f"==========================================")
    diff_formulas = []
    diff_values = []
    
    max_r = 258 if sheet_name == '1' else 43
    max_c = 59 if sheet_name == '1' else 18
    
    cells_checked = 0
    for r in range(1, max_r + 1):
        for c in range(1, max_c + 1):
            cells_checked += 1
            ref_f = ws_ref.cell(r, c).value
            gen_f = ws_gen.cell(r, c).value
            ref_v = ws_ref_val.cell(r, c).value
            gen_v = ws_gen_val.cell(r, c).value
            
            c_let = openpyxl.utils.get_column_letter(c)
            cell_id = f"{c_let}{r}"
            
            clean_ref_f = str(ref_f or '').strip().replace("'", "").upper()
            clean_gen_f = str(gen_f or '').strip().replace("'", "").upper()
            if clean_ref_f != clean_gen_f:
                diff_formulas.append((cell_id, ref_f, gen_f))
                
            if ref_v is not None or gen_v is not None:
                try:
                    num_ref = float(ref_v)
                    num_gen = float(gen_v)
                    if abs(num_ref - num_gen) > 0.05:
                        diff_values.append((cell_id, ref_v, gen_v))
                except (ValueError, TypeError):
                    if str(ref_v or '').strip() != str(gen_v or '').strip():
                        diff_values.append((cell_id, ref_v, gen_v))
                        
    print(f"Total cells checked: {cells_checked}")
    print(f"Formula differences: {len(diff_formulas)}")
    if diff_formulas:
        print(f"First 25 formula diffs:")
        for d in diff_formulas[:25]:
            print(f"   Cell {d[0]}: Ref={repr(d[1])} | Gen={repr(d[2])}")
    print(f"Value differences: {len(diff_values)}")
    if diff_values:
        print(f"First 25 value diffs:")
        for d in diff_values[:25]:
            print(f"   Cell {d[0]}: Ref={repr(d[1])} | Gen={repr(d[2])}")
