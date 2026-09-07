The idea of the Panel Build Sheet Ganarator:

1. Data source: JCSDB, excel export
2. Template source: templates.xlsx. The file contains tabs with connesponding to tab templates, i.e. APL panel template is in tab "apl", ET200 template in et200
3. The python code reads the export from the JCSDB, parses the data into a logical structue corresponding to the physical Panel-Slot(Card)-Channel relation.
4. The template is selected and filled based on the info from the JCSDB export

Details:
1. The templates use excel named cells, i.e. pbs_et200_tag_1 The naming system:
pbs - fixed prefix
et200 - template name, must match the excel tab name, currently only apl and et200 are allowed
tag - field name, can be anything as long as it's defined in named_ragnes_base (variable, see the code) and has a corresponting translation in jscdb_fields (variable, see the code)
1 - channel number or field number

The separator is always underscore, only small letters are allowed. an example 
pbs_apl_signal_type_8

pbs - fixed prefix
apl - APL panel template
signal_type - signal type column
8 - channel No 8

pbs_apl_base_unit_24

pbs - fixed prefix
apl - APL panel template
base_unit - base unit column
24 - channel No 24

pbs_apl_panel_tag_1

pbs - fixed prefix
apl - APL panel template
panel_tag - Panel Tag
1 - field number. The Panel Tag is not related to any channel, it's common for the template, but the code (currently) expects a number. Future development of the template and the code might change that.

