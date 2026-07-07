import openpyxl
import pprint
#import shutil
#import pathlib

#try:
#    file_to_rem = pathlib.Path("target.xlsx")
#    file_to_rem.unlink()
#except FileNotFoundError:
#    pass

template_file = "templates.xlsx"
jcsdb_file = "jcsdb_export.xlsx"
target_file = "new_panel.xlsx"
template_name = "card_type_1"
jscbd_fields = ["tag", "card_no", "card_type", "channel"]

panel_workbook = openpyxl.load_workbook(template_file)
card_type_1_template_sheet = panel_workbook[template_name]

new_card_1 = panel_workbook.copy_worksheet(card_type_1_template_sheet)
new_card_1.title = "new card 1"

panel_workbook.remove(card_type_1_template_sheet)

jcsdb_workbook = openpyxl.load_workbook(jcsdb_file)
jcsdb_worksheet = jcsdb_workbook.active

#Read data from the JCSDB export
header_row = None
card_data = {}
for r in jcsdb_worksheet.values:
    if header_row == None:
        header_row = {}
        col = 1
        for c in r:
            header_row.update({col : c})
            col += 1
    else:
        col = 1
        card = {}
        for c in r:
            card.update({header_row[col] : c})
            col += 1
        card_data.update({card["tag"] : card})

pprint.pp(card_data)
current_row = 2
for tag in card_data:
    new_card_1.cell(row=current_row, column=1, value=tag) #TODO conversion table do be developed when the templates are available
    new_card_1.cell(row=current_row, column=2, value=card_data[tag]["card_type"])
    new_card_1.cell(row=current_row, column=3, value=card_data[tag]["card_no"])
    new_card_1.cell(row=current_row, column=4, value=card_data[tag]["channel"])
    current_row += 1
 
panel_workbook.save(target_file)

