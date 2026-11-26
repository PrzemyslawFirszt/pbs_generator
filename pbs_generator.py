import configparser
import openpyxl
import pathlib
import pprint

#Read the config file
config = configparser.ConfigParser()
config_file = "config_pbs.ini"
config.optionxform = lambda option: option #Preserve capitals in keys
config.read(config_file)

#Get the config values
jcsdb_file = config.get("Input Data", "jcsdb_file", fallback="PANEL BUILD SHEET.xlsx")
target_file = config.get("Input Data", "target_file", fallback="new_panel.xlsx")
template_file = config.get("Input Data", "template_file", fallback="templates.xlsx")
#if not config.has_option("Input data", "pid_data_directory"):
#            self.log.warning('Missing "Input data" section "pid_data_directory" field in config. Falling back to tab "%s"', self.pid_data_directory)
template_sheet_names = dict(config["template sheet names"])
signal_type_to_template = dict(config["signal type to template"])
jcsdb_fields = dict(config["jcsdb fields"])

#["tag", "card_no", "card_type", "channel", "base_unit", "rail"]
named_ranges_base_raw = config.get('named ranges', 'bases').split(',')
#Trim spaces that come from the list separeded by commas in config
#named_ranges_base = []
#for entry in named_ranges_base_raw:
#    named_ranges_base.append(entry.replace(' ',''))
named_ranges_base = [entry.strip() for entry in named_ranges_base_raw]

#Prepare reversed dictionary of JCSDB fields
jcsdb_fields_reversed = {v: k for k, v in jcsdb_fields.items()}

#Read data from the JCSDB export
jcsdb_workbook = openpyxl.load_workbook(jcsdb_file)
jcsdb_worksheet = jcsdb_workbook.active

header_row = None
panel_data = {}
for r in jcsdb_worksheet.values:
    if header_row == None:
        header_row = {}
        col = 1
        for c in r:
            try:
                pbs_name = jcsdb_fields_reversed[c]
            except KeyError: #That skips the columns that are not defined in the config file
                print("Undefinded column found in the JCSDB:", c)
                raise SystemExit(1)

            header_row.update({col : pbs_name})
            col += 1
    else:
        col = 1
        channel_data = {}

        #Read channel data
        for c in r:
            #channel_data.update({header_row[col] : c})
            channel_data[header_row[col]] = c
            col += 1
        try:
            panel_tag = str(channel_data["panel_tag"])
            channel_no = str(channel_data["channel_no"])
            slot_no = str(channel_data["slot_no"])
        except KeyError as e:
            print(f"Missing field: {e}")
            continue

        #Rename fields to pbs_[jcsdb_field]_[channel_no]
        for field in list(channel_data):
            channel_data["pbs_" + field + "_" + channel_no] = channel_data.pop(field)

        panel_data.setdefault(panel_tag, {})
        panel_data[panel_tag].setdefault(slot_no, {})
        #panel_data[panel_tag][slot_no].update({channel_no : channel_data})
        panel_data[panel_tag][slot_no][channel_no] = channel_data

#Load workbook with templates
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
        for dict_entry, channel in card_data.items():
            signal_type = channel.get(f"pbs_signal_type_{dict_entry}")
            if signal_type:
                break
            else:
                continue
        #signal_type = card_data[dict_entry]["pbs_signal_type_" + str(dict_entry)]
        card_type = signal_type_to_template[signal_type]

        template_sheet_name = template_sheet_names[card_type]
        template_sheet = panel_workbook[template_sheet_name]

        #Create a new sheet based on the selected tempalte
        new_card = panel_workbook.copy_worksheet(template_sheet)
        new_card.title = card_type + " card " + str(card)

        for channel_no in card_data:
            #Filling to named range
            #Generate all possible combinations using named_ranges_base and channel number up to 24. If combination exist as a named range in the template - fill the values
            for named_cell in named_ranges_base:
                named_field = "pbs_" + named_cell + "_" + str(channel_no)
                named_field_with_card = "pbs_" + card_type + "_" + named_cell + "_" + str(channel_no)
                #if named_field_with_card == "pbs_et200_tag_1":
                #    breakpoint()
                try:
                    cell, dest = next(panel_workbook.defined_names[named_field_with_card].destinations)
                    new_card[dest] = card_data[str(channel_no)][named_field]
                except KeyError:
                    pass

#Remove the templates before saving the output file
for template in template_sheets:
    panel_workbook.remove(template)

#Remove the old output file, if exists
try:
    file_to_rem = pathlib.Path(target_file)
    file_to_rem.unlink()
except FileNotFoundError:
    pass

#Save the new output file
panel_workbook.save(target_file)
