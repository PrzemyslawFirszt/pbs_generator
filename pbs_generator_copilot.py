import configparser
import openpyxl
import pathlib
import re

# Read the config file
config = configparser.ConfigParser()
config_file = "config_pbs.ini"
config.optionxform = lambda option: option #Preserve capitals in keys
config.read(config_file)

# Get the config values
jcsdb_file = config.get("Input Data", "jcsdb_file", fallback="PANEL BUILD SHEET.xlsx")
output_directory = config.get("Input Data", "output_directory", fallback=".")
template_file = config.get("Input Data", "template_file", fallback="templates.xlsx")

template_sheet_names = dict(config["template sheet names"])
signal_type_to_template = dict(config["signal type to template"])
jcsdb_fields = dict(config["jcsdb fields"])

named_ranges_base_raw = config.get("named ranges", "bases").split(",")
named_ranges_base = [entry.strip() for entry in named_ranges_base_raw]

# Prepare reversed dictionary of JCSDB fields
jcsdb_fields_reversed = {v: k for k, v in jcsdb_fields.items()}

# Read data from the JCSDB export
jcsdb_workbook = openpyxl.load_workbook(jcsdb_file)
jcsdb_worksheet = jcsdb_workbook.active

header_row = None
panel_data = {}

for r in jcsdb_worksheet.values:
    if header_row is None:
        header_row = {}
        col = 1

        for c in r:
            try:
                pbs_name = jcsdb_fields_reversed[c]
            except KeyError:
                print("Undefined column found in the JCSDB:", c)
                raise SystemExit(1)

            header_row[col] = pbs_name
            col += 1
    else:
        col = 1
        channel_data = {}
        # Read channel data
        for c in r:
            channel_data[header_row[col]] = c
            col += 1
        try:
            panel_tag = str(channel_data["panel_tag"])
            channel_no = str(channel_data["channel_no"])
            slot_no = str(channel_data["slot_no"])
        except KeyError as e:
            print(f"Missing field: {e}")
            continue
        # Rename fields to pbs_[jcsdb_field]_[channel_no]
        for field in list(channel_data):
            channel_data["pbs_" + field + "_" + channel_no] = channel_data.pop(field)

        panel_data.setdefault(panel_tag, {})
        panel_data[panel_tag].setdefault(slot_no, {})
        panel_data[panel_tag][slot_no][channel_no] = channel_data

# Generate one workbook per panel
for panel in panel_data:
    print("Generating workbook for panel:", panel)
    panel_workbook = openpyxl.load_workbook(template_file)

    # Load templates
    template_sheets = []
    for template in template_sheet_names.values():
        template_sheets.append(panel_workbook[template])

    # Process cards
    for card in panel_data[panel]:
        card_data = panel_data[panel][card]
        # Use first channel card type for the entire card
        signal_type = None
        for channel_no, channel in card_data.items():
            signal_type = channel.get(f"pbs_signal_type_{channel_no}")
            if signal_type:
                break

        if signal_type is None:
            print(f"No signal type found for panel {panel}, card {card}")
            continue

        try:
            card_type = signal_type_to_template[signal_type]
        except KeyError:
            print(f"No template mapping for signal type '{signal_type}'")
            continue

        template_sheet_name = template_sheet_names[card_type]
        template_sheet = panel_workbook[template_sheet_name]

        # Create a new sheet based on the selected template
        new_card = panel_workbook.copy_worksheet(template_sheet)
        new_card.title = card_type + " card " + str(card)

        # Fill named ranges
        for channel_no in card_data:
            for named_cell in named_ranges_base:
                named_field = "pbs_" + named_cell + "_" + str(channel_no)
                named_field_with_card = "pbs_" + card_type + "_" + named_cell + "_" + str(channel_no)

                try:
                    _, dest = next(panel_workbook.defined_names[named_field_with_card].destinations)
                    new_card[dest] = card_data[channel_no][named_field]

                except (KeyError, StopIteration):
                    pass

    # Remove the templates before saving
    for template in template_sheets:
        panel_workbook.remove(template)

    # Build output filename
    safe_panel_name = re.sub(r'[<>:"/\\|?*]', "_", panel)
    
    output_file = str(pathlib.Path(output_directory) / (safe_panel_name + ".xlsx"))

    # Remove old file if it exists
    try:
        pathlib.Path(output_file).unlink()
    except FileNotFoundError:
        pass

    # Save workbook
    panel_workbook.save(output_file)
    print("Created:", output_file)
print("Finished")
