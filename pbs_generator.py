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
template_sheet_names = {"apl" : "apl", "et200":"et200"} #"template name in JSCDB" : "sheet name"
jcsdb_file = "jcsdb_export.xlsx"
target_file = "new_panel.xlsx"
template_name = "card_type_1"
jscbd_fields = ["tag", "card_no", "card_type", "channel", "base_unit", "rail"]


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
        channel_data = {}

        #Read channel data
        for c in r:
            channel_data .update({header_row[col] : c})
            col += 1
        
        channel_no = str(channel_data["channel"])
        card_type = channel_data["card_type"]
        card_no = str(channel_data["card_no"])

        #Rename fields to pbs_[jcsdb_field]_[channel_no]
        for field in list(channel_data):
            channel_data["pbs_" + field + "_" + channel_no] = channel_data.pop(field)

        #Store channel data in card_data, under channel_no
        if not (card_no in card_data):
            card_data[card_no] = {}
        card_data[card_no].update({channel_no : channel_data})

#pprint.pp(card_data)

#Load workbook and templates
panel_workbook = openpyxl.load_workbook(template_file)
#Load templates
template_sheets = []
for template in template_sheet_names.values():
    template_sheets.append(panel_workbook[template_sheet_names[template]])

#Pick the correct template
#if card_type == "apl":
#    template_sheet = panel_workbook[template_sheet_names["apl"]]
#elif card_type == "et200":
#    template_sheet = panel_workbook[template_sheet_names["et200"]]

for card in card_data:
    #Use first channel card type for the entire card #TODO channel 1 might not be filled
    card_type = card_data[card]["1"]["pbs_card_type_1"]
    template_sheet_name = template_sheet_names[card_type]
    template_sheet = panel_workbook[template_sheet_name]

    #Create a new shhet based on the selected tempalte
    new_card = panel_workbook.copy_worksheet(template_sheet)
    new_card.title = card_type + " card " + str(card)

    for channel_no in card_data[card]:
        #Filling to named range
        named_ranges_base = ["tag", "base_unit", "rail", "rev", "by", "chkd", "app", "date", "rev_title", "project_no", "doc_title", "doc_no", "rio_panel_tag"]
        #Generate all possible combinations using named_ranges_base and channel number up to 24. If combination exist as a named range in the template - fill the values
        for named_cell in named_ranges_base:
            named_field = "pbs_" + named_cell + "_" + str(channel_no)
            named_field_with_card = "pbs_" + card_type + "_" + named_cell + "_" + str(channel_no)
            try:
                #print(panel_workbook.defined_names[full_named_field])
                cell, dest = next(panel_workbook.defined_names[named_field_with_card].destinations)
                new_card[dest] = card_data[card][str(channel_no)][named_field]
            except KeyError:
                pass

#Remove the templates befora saving the output file
for template in template_sheets:
    panel_workbook.remove(template)

panel_workbook.save("template_b_output.xlsx")
