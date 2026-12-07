import configparser
import openpyxl
import pathlib
import re

# Read the config file
config = configparser.ConfigParser()

config_file = "config_pbs.ini"

config.optionxform = lambda option: option # Preserve capitals in keys

config.read(config_file)

# Get the config values
jcsdb_file = config.get("Input Data", "jcsdb_file", fallback="PANEL BUILD SHEET.xlsx")
output_directory = config.get("Input Data", "output_directory", fallback=".")
template_file = config.get("Input Data", "template_file", fallback="templates.xlsx")

template_sheet_names = dict(config["template sheet names"])
io_type_to_template = dict(config["io type to template"])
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
            io_type = str(channel_data["io_type"])
            base_unit = str(channel_data["base_unit"])
        except KeyError as e:
            print(f"Missing field: {e}")
            continue

        # Rename fields to pbs_[jcsdb_field]_[channel_no]
        for field in list(channel_data):
            channel_data["pbs_" + field + "_" + channel_no] = channel_data.pop(field)

        # APL -> one sheet per Base Unit
        if io_type.startswith("APL"):
            group_key = base_unit
            member_key = slot_no

        # ET200 -> one sheet per Card Slot
        else:
            group_key = slot_no
            member_key = channel_no

        panel_data.setdefault(panel_tag, {})
        panel_data[panel_tag].setdefault(group_key, {})
        panel_data[panel_tag][group_key][member_key] = channel_data

# Generate one workbook per panel
for panel in panel_data:
    print("Generating workbook for panel:", panel)
    panel_workbook = openpyxl.load_workbook(template_file)
    # Load templates
    template_sheets = []
    for template in template_sheet_names.values():
        template_sheets.append(panel_workbook[template])
    # Process cards / base units
    for card in sorted(panel_data[panel]):
        card_data = panel_data[panel][card]
        # Use first record to determine card type
        io_type = None
        for record in card_data.values():
            for key, value in record.items():
                if key.startswith("pbs_io_type_"):
                    io_type = value
                    break
            if io_type:
                break

        if io_type is None:
            print(f"No IO type found for panel {panel}, group {card}")
            continue

        try:
            card_type = io_type_to_template[io_type]
        except KeyError:
            print(f"No template mapping for IO type '{io_type}'")
            continue

        template_sheet_name = template_sheet_names[card_type]
        template_sheet = panel_workbook[template_sheet_name]

        # Create a new sheet based on the selected template
        new_card = panel_workbook.copy_worksheet(template_sheet)

        if card_type == "apl":
            new_card.title = str(card)[:31]
        else:
            new_card.title = (card_type + " card " + str(card))[:31]

        # Fill named ranges
        for member_key, record in card_data.items():
            if card_type == "apl":
                target_suffix = member_key
            else:
                target_suffix = member_key

            for named_cell in named_ranges_base:

                source_key = None

                for key in record:

                    if key.startswith("pbs_" + named_cell + "_"):
                        source_key = key
                        break

                if source_key is None:
                    continue

                named_field_with_card = (
                    "pbs_"
                    + card_type
                    + "_"
                    + named_cell
                    + "_"
                    + str(target_suffix)
                )
                #print(named_field_with_card, record[source_key])

                try:
                    _, dest = next(
                        panel_workbook
                        .defined_names[named_field_with_card]
                        .destinations
                    )

                    new_card[dest] = record[source_key]

                except (KeyError, StopIteration):
                    pass

    # Remove the templates before saving
    for template in template_sheets:
        panel_workbook.remove(template)

    # Build output filename
    safe_panel_name = re.sub(r'[<>:"/\\|?*]', "_", panel)

    output_file = str(
        pathlib.Path(output_directory)
        / (safe_panel_name + ".xlsx")
    )

    # Remove old file if it exists
    try:
        pathlib.Path(output_file).unlink()
    except FileNotFoundError:
        pass

    # Save workbook
    panel_workbook.save(output_file)

    print("Created:", output_file)

print("Finished")
