with open('e:/Academics/Mongo/edit_report_to_cli.py', 'r', encoding='utf-8') as f:
    lines = f.readlines()

for i, l in enumerate(lines):
    if '10. Power BI' in l and 'add_h1' in l:
        print(f"Line {i+1}: {l.strip()}")
        for j in range(i, min(i+70, len(lines))):
            print(lines[j], end='')
        break
