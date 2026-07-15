import openpyxl
named_ranges_base = ["tag", "base_unit", "rail", "rev", "by", "chkd", "app", "date", "rev_title", "project_no", "doc_title", "doc_no", "rio_panel_tag"]
named_ranges = ["pbs_tag_1",
                "pbs_tag_2",
                "pbs_tag_3",
                "pbs_rio_panel_tag"

               ]
data = {"pbs_tag_1" : "FIT_1",
        "pbs_tag_2" : "FIT_2",
        "pbs_tag_3" : "FIT_3",
        "pbs_rio_panel_tag" : "Panel Tag RIO-001"
        }

workbook = openpyxl.load_workbook("template_b.xlsx")
worksheet_1 = workbook.active

for entry in data:
    cell, dest = next(workbook.defined_names[entry].destinations)
    worksheet_1[dest] = data[entry]

workbook.save("our test file.xlsx")

