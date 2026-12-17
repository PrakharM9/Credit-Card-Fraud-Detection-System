with open('e:/Academics/Mongo/edit_report_to_cli.py', 'r', encoding='utf-8') as f:
    text = f.read()

target = '    ]\n\n    # Append Power BI Dashboard Figure'
replacement = '''    ]

    for fpath, fcaption, fdesc in appendix_screenshots:
        if os.path.exists(fpath):
            add_h2(fcaption)
            p_img = doc.add_paragraph()
            p_img.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_img.paragraph_format.space_before = Pt(6)
            p_img.paragraph_format.space_after = Pt(4)
            run_img = p_img.add_run()
            run_img.add_picture(fpath, width=Inches(5.8))

            p_cap = doc.add_paragraph()
            p_cap.alignment = WD_ALIGN_PARAGRAPH.CENTER
            p_cap.paragraph_format.space_after = Pt(6)
            r_cap = p_cap.add_run(fcaption)
            r_cap.font.name = "Times New Roman"
            r_cap.font.size = Pt(10)
            r_cap.font.italic = True

            add_p(fdesc, space_after=12)
            doc.add_paragraph().paragraph_format.space_after = Pt(4)

    # Append Power BI Dashboard Figure'''

if target in text:
    text = text.replace(target, replacement)
    with open('e:/Academics/Mongo/edit_report_to_cli.py', 'w', encoding='utf-8') as f:
        f.write(text)
    print("Loop successfully inserted!")
else:
    print("Error: target not found!")
