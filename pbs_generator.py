import openpyxl
import pprint

#try:
#    file_to_rem = pathlib.Path("target.xlsx")
#    file_to_rem.unlink()
#except FileNotFoundError:
#    pass

template_file = "templates.xlsx"
template_sheet_names = {"apl" : "apl", "et200":"et200"} #"template name in JSCDB" : "sheet name"
signal_type_to_template = {"APL-AI" : "apl", "RIO-AO" : "et200", "RIO-AI" : "et200", "RIO-DO" : "et200", "RIO-DI" : "et200"}
jcsdb_file = "PANEL BUILD SHEET.xlsx"
target_file = "new_panel.xlsx"
template_name = "card_type_1"
#["tag", "card_no", "card_type", "channel", "base_unit", "rail"]
named_ranges_base = ["tag",
                     "base_unit",
                     "signal_type",
                     "rio_panel_tag",
                     "slot_no",
                     "rail", 
                     "rev",
                     "by",
                     "chkd",
                     "app",
                     "date",
                     "rev_title",
                     "project_no",
                     "doc_title",
                     "doc_no",
                     "panel_tag"]

jcsdb_fields = {"tag":"IO Tag Name",
                "base_unit":"Base Unit",
                "slot_no":"Card Slot",
                "channel_no":"Channel",
                "signal_type":"Signal Type",
                "tag_status":"Tag Status", # Ignored
                "pid":"Pid", # Ignored
                "panel_tag":"Panel",
                "panel_type":"Panel Type",
                "process_area":"Process Area" # Ignored
}
jcsdb_fields_reversed = {v: k for k, v in jcsdb_fields.items()}

jcsdb_workbook = openpyxl.load_workbook(jcsdb_file)
jcsdb_worksheet = jcsdb_workbook.active

#Read data from the JCSDB export
header_row = None
panel_data = {}
for r in jcsdb_worksheet.values:
    if header_row == None:
        header_row = {}
        col = 1
        for c in r:
            pbs_name = jcsdb_fields_reversed[c]
            header_row.update({col : pbs_name})
            col += 1
    else:
        col = 1
        channel_data = {}

        #Read channel data
        for c in r:
            channel_data .update({header_row[col] : c})
            col += 1
        
        panel_tag = str(channel_data["panel_tag"])
        channel_no = str(channel_data["channel_no"])
        slot_no = str(channel_data["slot_no"])
        #Rename fields to pbs_[jcsdb_field]_[channel_no]
        for field in list(channel_data):
            channel_data["pbs_" + field + "_" + channel_no] = channel_data.pop(field)

        if not (panel_tag in panel_data):
            panel_data[panel_tag] = {}
        if not (slot_no in panel_data[panel_tag]):
            panel_data[panel_tag][slot_no] = {}

        panel_data[panel_tag][slot_no].update({channel_no : channel_data})


#Load workbook and templates
panel_workbook = openpyxl.load_workbook(template_file)
#Load templates
template_sheets = []
for template in template_sheet_names.values():
    template_sheets.append(panel_workbook[template_sheet_names[template]])

for panel in panel_data:
    for card in panel_data[panel]:
        #Use first channel card type for the entire card #TODO card 1 channel 1 might not be filled
        card_data = panel_data[panel][card]
        #Take the first entry form dictionary. All signal types on a card should be the same
        dict_entry = list(card_data)[0]
        signal_type = card_data[dict_entry]["pbs_signal_type_" + str(dict_entry)]
        card_type = signal_type_to_template[signal_type]

        template_sheet_name = template_sheet_names[card_type]
        template_sheet = panel_workbook[template_sheet_name]

        #Create a new shhet based on the selected tempalte
        new_card = panel_workbook.copy_worksheet(template_sheet)
        new_card.title = card_type + " card " + str(card)

        for channel_no in card_data:
            #Filling to named range
            #Generate all possible combinations using named_ranges_base and channel number up to 24. If combination exist as a named range in the template - fill the values
            for named_cell in named_ranges_base:
                named_field = "pbs_" + named_cell + "_" + str(channel_no)
                named_field_with_card = "pbs_" + card_type + "_" + named_cell + "_" + str(channel_no)
                try:
                    cell, dest = next(panel_workbook.defined_names[named_field_with_card].destinations)
                    new_card[dest] = card_data[str(channel_no)][named_field]
                except KeyError:
                    pass

#Remove the templates befora saving the output file
for template in template_sheets:
    panel_workbook.remove(template)

panel_workbook.save(target_file)
