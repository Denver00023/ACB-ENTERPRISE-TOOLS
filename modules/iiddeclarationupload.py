import io
import os
import re
from datetime import datetime
import pandas as pd
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
import streamlit as st

# ---------------------------------------------------------------------------
# Exact Target Schemas (Row 1 = Mandatory Flags, Row 2 = Exact Column Headers)
# ---------------------------------------------------------------------------
SHEET_SCHEMAS = {
    "DECLARATION": {
        "mandatory": [
            "Mandatory", "Mandatory", None, None, "Mandatory", "Mandatory",
            None, "Mandatory", None, "Mandatory", "Mandatory", None, None, None, None
        ],
        "headers": [
            "Transaction No.", "Cargo Control Number", "Message Function",
            "Amendment Reason", "Port Of Release", "Sub Location",
            "Estimated Time Of Arrival (Mmddyyyyhhmm)", "CAD Type",
            "GST Registration Number", "Shipment Type",
            "Mode Of Transport (1,2,6,7,8,9)", "Container Number", "AWB/BOL#",
            "Auto Generate CAD (Y/N)", "Auto Submit CAD (Y/N)"
        ],
    },
    "PARTIES": {
        "mandatory": [
            "Mandatory", "Mandatory", "Mandatory", "Mandatory", None, "Mandatory",
            "Mandatory", "Mandatory", "Mandatory", None, "Mandatory", "Mandatory",
            "Mandatory", "Mandatory", "Mandatory", "Mandatory", None, None, None, None
        ],
        "headers": [
            "Transaction No.", "Cargo Control Number", "Invoice Number", "Party Type",
            "Party ID", "Party Identifier", "Name", "Address", "City", "State",
            "Postal Code", "Country", "Information Contact Name", "Information Email",
            "Information Fax", "Information Phone", "Coordination Name",
            "Coordination Email", "Coordination Fax", "Coordination Phone"
        ],
    },
    "INVOICES": {
        "mandatory": [
            "Mandatory", "Mandatory", "Mandatory", "Mandatory", "Mandatory", None,
            "Mandatory", "Mandatory", None, "Mandatory", None, None, "Mandatory",
            "Mandatory", "Mandatory", "Mandatory", "Mandatory", None, None,
            "Mandatory", None
        ],
        "headers": [
            "Transaction No.", "Cargo Control Number", "Invoice Number",
            "Invoice Date (Mmddyyyy)", "Exportation Country", "Exportation State",
            "Direct Shipment Date (Mmddyyyy)", "Direct Shipment Country",
            "Direct Shipment State", "Invoice Total Amount", "Total Addition",
            "Total Deduction", "Currency", "Invoice Quantity", "Invoice Quantity UOM",
            "Weight/Volume", "Weight/Volume UOM", "Measured Attribute",
            "US Exit Port", "Value For Duty Code", "Freight Charges"
        ],
    },
    "ITEMS": {
        "mandatory": [
            "Mandatory", "Mandatory", "Mandatory", None, "Mandatory", "Mandatory",
            None, "Mandatory", "Mandatory", "Mandatory", "Mandatory", None,
            None, None, None, None, None, None, "Mandatory", "Mandatory"
        ] + [None] * 32,
        "headers": [
            "Transaction Number", "Invoice Number", "Line Number", "ProductID",
            "HS Code", "Item Description", "Tariff Treatment Code", "Weight/Quantity",
            "Unit Price", "Goods Total Value", "Country Of Origin", "State Of Origin",
            "Inner Quantity", "Inner UOM", "Intermediate Quantity", "Intermediate UOM",
            "Outer Quantity", "Outer UOM", "No Hierarchy Quantity", "No Hierarchy UOM",
            "Shipping Mark Description", "Item Net Weight", "Item Net Weight UOM",
            "Item Gross Weight", "Item Gross Weight UOM", "Unit Weight", "Unit Weight UOM",
            "Unit Volume", "Unit Volume UOM", "Radioactivity", "Radioactivity UOM",
            "Composition", "Material", "Weaving", "Gender", "Special Authority/OIC",
            "Control Quantity", "Control Quantity UOM", "Alcohol Percentage",
            "Excise Tax Code", "DRL Program", "Permit", "SIMA Subject Code",
            "Surtax Subject Code", "Surtax Code", "Safeguard Subject Code",
            "Safeguard Code", "Trade Term Code", "Relieved Amount",
            "Remission Currency", "Related PGA Hints", "LPCO ID"
        ],
    },
    "CFIA": {
        "mandatory": ["Mandatory", "Mandatory", "Mandatory", None, None, None, None, None],
        "headers": [
            "Invoice Number", "Line Number", "Program Code", "AIRS Extension Code",
            "AIRS End Use", "AIRS Miscellaneous", "AIRS Registration Type",
            "AIRS Registration Number"
        ],
    },
    "CNSC": {
        "mandatory": ["Mandatory", "Mandatory", "Mandatory", None, None, None],
        "headers": [
            "Invoice Number", "Line Number", "Program Code", "UNDG",
            "Categorization", "Chemical Specification"
        ],
    },
    "DFO": {
        "mandatory": [
            "Mandatory", "Mandatory", "Mandatory", None, None, None, None, None,
            "Mandatory", None, None, None, "Mandatory"
        ] + [None] * 9,
        "headers": [
            "Invoice Number", "Line Number", "Program Code", "Intended Use",
            "Trademark Name", "Common Name", "Model Name", "Genus/Species Name",
            "Life Stage", "Gender", "Taxonomical Serial Number", "Name of Commission",
            "Genetic Modification Indicator", "Genetic Modification Description",
            "Gene(s) Nucleotide Sequence", "Purpose of Genetic Modification",
            "Compliance Statement", "Process Type", "Duration Type", "Duration",
            "Party Identifier", "Party Name"
        ],
    },
    "ECCC": {
        "mandatory": ["Mandatory", "Mandatory", "Mandatory"] + [None] * 40,
        "headers": [
            "Invoice Number", "Line Number", "Program Code", "Intended Use Code",
            "CAS Registry Number", "Purpose", "Common Name", "Scientific Name",
            "Age", "Life Stage", "Gender", "Identification Tag, affixed",
            "Identification Tattoo", "Authority Registered Number",
            "Identification Wingband", "Leg Band", "Marking/Label Number",
            "Taxonomical Serial Number", "APHIAID", "Source of the Specimen",
            "Identification of ECCC Regulated Goods", "Make of Machine",
            "Model of Machine", "Model Year of Machine", "Make of Vehicle",
            "Model of Vehicle", "Vehicle Identification Number",
            "Model Year of Vehicle", "Make of Engine", "Model of Engine",
            "Model Year of Engine", "Engine Manufacturer", "Engine Power Rating",
            "Engine Identification Number", "Engine Family Name",
            "Vehicle Test Group", "Evaporative Family Name", "ECCC- Vehicle Class",
            "ECCC - Engine Class", "Exception Processes",
            "Alternative Standard of Engine", "Compliance Statement",
            "Type of Component"
        ],
    },
    "GAC": {
        "mandatory": ["Mandatory", "Mandatory", "Mandatory", None, None, None, None, None],
        "headers": [
            "Invoice Number", "Line Number", "Program Code",
            "Free Trade Agreement Processing Code", "GAC Annex Code",
            "Exception Processes", "Compliance Statement", "Type of Component"
        ],
    },
    "HC": {
        "mandatory": ["Mandatory", "Mandatory", "Mandatory", "Mandatory"] + [None] * 12,
        "headers": [
            "Invoice Number", "Line Number", "Program Code", "Commodity Type",
            "UNDG", "Intended Use", "Compliance Statement", "Product Name",
            "Brand Name", "CAS Name", "Model Number", "Model Designation",
            "GS1 Global Trade Identification Number", "FDA Product Code",
            "Exception Processes", "Type of Component"
        ],
    },
    "NRCAN": {
        "mandatory": ["Mandatory", "Mandatory", "Mandatory"] + [None] * 8,
        "headers": [
            "Invoice Number", "Line Number", "Program Code", "UNDG",
            "Commodity Type", "Purpose", "Product Name", "Brand Name",
            "Model Name", "Authorized Product Identifier", "Authorized Product Name"
        ],
    },
    "PHAC": {
        "mandatory": ["Mandatory", "Mandatory", "Mandatory", None, "Mandatory", "Mandatory", None],
        "headers": [
            "Invoice Number", "Line Number", "Program Code", "UNDG",
            "Intended Use", "Commodity Type", "Exception Processes"
        ],
    },
    "TC": {
        "mandatory": ["Mandatory", "Mandatory", "Mandatory"] + [None] * 20,
        "headers": [
            "Invoice Number", "Line Number", "Program Code", "Reason for Import",
            "Brand Name", "Tire Class", "Tire Type", "Tire Size",
            "Make of Vehicle", "Model of Vehicle", "Vehicle Class",
            "Vehicle Identification Number", "Model Year", "Vehicle Condition",
            "Vehicle Title Status", "Vehicle Status", "Chassis Manufacturer",
            "Chassis Make", "Chassis Model", "Chassis Year",
            "Vehicle Mileage(KMS)", "Importer Language", "Compliance Statement"
        ],
    },
}

ORDERED_OUTPUT_SHEETS = [
    "ReadMe", "DECLARATION", "PARTIES", "INVOICES", "ITEMS",
    "PGA Guidelines",
    "CFIA", "CNSC", "DFO", "ECCC", "GAC", "HC", "NRCAN", "PHAC", "TC"
]

# ---------------------------------------------------------------------------
# Reference Sheet Builders (ReadMe & PGA Guidelines)
# ---------------------------------------------------------------------------
README_ROWS = [
    ["Sheet Name", "Field Name", "Syntax", "Field Length/Data Type", "Remarks"],
    ["DECLARATION", "Transaction Number", "Mandatory", "1…9N", "Enter a sequential number for each declaration. Use the same Transaction Number on related rows across other sheets."],
    ["DECLARATION", "Cargo Control Number", "Mandatory", "5…25AN", "Enter the Cargo Control Number associated with the declaration."],
    ["DECLARATION", "Message Function", "Optional", "-", "Select from dropdown: 9 - Original, 4 - Change, 52 - Amendment, 1 - Cancel."],
    ["DECLARATION", "Amendment Reason", "Conditional", "-", "Required for amendments: 20 - Description of goods, 30 - In-bond port/sub-location code, 35 - Clerical error, 60 - Not elsewhere specified, 65 - Overage increase, 70 - Shortage decrease."],
    ["DECLARATION", "Port of Release", "Mandatory", "4N", "Enter the 4-digit CBSA Port of Release code."],
    ["DECLARATION", "Sub Location", "Mandatory", "4N", "Enter the 4-digit CBSA Sub-Location code."],
    ["DECLARATION", "Estimated Time Of Arrival", "Optional", "12N", "Enter in MMDDYYYYHHMM format (e.g., 092320261430)."],
    ["DECLARATION", "CAD Type", "Mandatory", "-", "Select from dropdown: AB - For Release, LV - F-type."],
    ["DECLARATION", "GST Registration Number", "Optional", "1…10N", "Enter the GST Registration Number where applicable."],
    ["DECLARATION", "Shipment Type (C/P)", "Mandatory", "-", "Select from dropdown: C - Commercial, P - Personal."],
    ["DECLARATION", "Mode Of Transport", "Mandatory", "-", "Select from dropdown: 1 - Air, 2 - Highway, 6 - Rail, 7 - Pipeline, 8 - Commercial Hand Carried Goods, 9 - Marine."],
    ["DECLARATION", "Container Number", "Optional", "11AN", "Enter the container number where applicable."],
    ["DECLARATION", "AWB/BOL#", "Optional", "1…25AN", "Enter the applicable Air Waybill or Bill of Lading number."],
    ["DECLARATION", "Auto Generate CAD (Y/N)", "Optional", "-", "Select from dropdown: Y - Yes, N - No."],
    ["DECLARATION", "Auto Submit CAD (Y/N)", "Optional", "-", "Select from dropdown: Y - Yes, N - No."],
    ["PARTIES", "Transaction Number", "Mandatory", "1…9N", "Sequential number linking related rows across sheets."],
    ["PARTIES", "Cargo Control Number", "Mandatory", "5…25AN", "Cargo Control Number associated with the declaration."],
    ["PARTIES", "Invoice Number", "Mandatory", "1…35AN", "Must match an Invoice Number on the INVOICES sheet. Not required for IMP or CBR party types."],
    ["PARTIES", "Party Type", "Mandatory", "-", "Mandatory minimums: IMP (Importer), CBR (Customs Broker), VEN (Vendor). Other types: DEC, ACC, DLP, ULC."],
    ["PARTIES", "PartyID", "Optional", "1…35AN", "Saved PartyID to automatically retrieve details from the database."],
    ["PARTIES", "Party Identifier", "Mandatory", "1…35AN", "Party identifier (not required if valid PartyID is used)."],
    ["PARTIES", "Name", "Mandatory", "1…210AN", "Party name (not required if valid PartyID is used)."],
    ["PARTIES", "Address", "Mandatory", "1…105AN", "Party address (not required if valid PartyID is used)."],
    ["PARTIES", "City", "Mandatory", "1…35AN", "City name (not required if valid PartyID is used)."],
    ["PARTIES", "State", "Conditional", "-", "Required for Canada or US. Canadian provinces (AB, BC, etc.) or US State codes."],
    ["PARTIES", "Postal Code", "Mandatory", "1…9AN", "Postal/ZIP code (not required if valid PartyID is used)."],
    ["PARTIES", "Country", "Mandatory", "2A", "2-character ISO country code (not required if valid PartyID is used)."],
    ["PARTIES", "Information Contact Name", "Mandatory", "1..70AN", "Information contact name."],
    ["PARTIES", "Information Email", "Mandatory", "1..50AN", "Information contact email address."],
    ["PARTIES", "Information Fax", "Mandatory", "1..50AN", "Information contact fax number."],
    ["PARTIES", "Information Phone", "Mandatory", "1..50AN", "Information contact phone number."],
    ["INVOICES", "Transaction Number", "Mandatory", "1…9N", "Sequential number linking related rows across sheets."],
    ["INVOICES", "Cargo Control Number", "Mandatory", "5…25AN", "Cargo Control Number associated with the declaration."],
    ["INVOICES", "Invoice Number", "Mandatory", "1…35AN", "Invoice Number for the invoice."],
    ["INVOICES", "Invoice Date", "Mandatory", "MMDDYYYY", "Enter Invoice Date in MMDDYYYY format."],
    ["INVOICES", "Exportation Country", "Mandatory", "2A", "2-character ISO country code where goods were exported from."],
    ["INVOICES", "Direct Shipment Date", "Mandatory", "MMDDYYYY", "Enter Direct Shipment Date in MMDDYYYY format."],
    ["INVOICES", "Direct Shipment Country", "Mandatory", "2A", "2-character ISO country code of direct shipment."],
    ["INVOICES", "Invoice Total Amount", "Mandatory", "10N", "Total invoice amount."],
    ["INVOICES", "Currency", "Mandatory", "-", "ISO currency code (e.g., CAD, USD)."],
    ["INVOICES", "Invoice Quantity", "Mandatory", "15N", "Total invoice quantity."],
    ["INVOICES", "Invoice Quantity UOM", "Mandatory", "-", "Select UOM from dropdown (e.g., EA, PK, CT)."],
    ["INVOICES", "Weight/Volume", "Mandatory", "15N", "Total weight or volume for the invoice."],
    ["INVOICES", "Weight/Volume UOM", "Mandatory", "-", "Select UOM from dropdown (e.g., KGM, LBR)."],
    ["INVOICES", "Value for Duty Code", "Mandatory", "2N", "Applicable Value for Duty Code (e.g., 13)."],
    ["ITEMS", "Transaction Number", "Mandatory", "1…9N", "Sequential number linking related rows across sheets."],
    ["ITEMS", "Invoice Number", "Mandatory", "1…35AN", "Invoice Number associated with the item."],
    ["ITEMS", "Line Number", "Mandatory", "1…3N", "Sequential Line Number within the invoice."],
    ["ITEMS", "HS Code", "Mandatory", "10N", "10-digit HS Code without periods or spaces."],
    ["ITEMS", "Item Description", "Mandatory", "2…256AN", "Clear and detailed description of the item."],
    ["ITEMS", "Related PGA Hints", "-", "-", "Indicates matched PGA agencies / hints from IID MASTERFILE HSCODE."],
    ["GENERAL", "ReadMe / PGA Guidelines", "-", "-", "Reference sheets only. Enter upload data on declaration, invoice, party, item, or PGA sheets."],
]

PGA_GUIDELINES_ROWS = [
    ["Agency / Field", "Code", "Default / Trigger Scope", "Remarks"],
    
    # CFIA (Canadian Food Inspection Agency)
    ["CFIA (Canadian Food Inspection Agency)", "CFIA0", "HS Ch. 01–24, 44 (Wood/Food/Plants)", "AIRS End Use 46 (Personal/Commercial consumption); AIRS Extension required."],
    ["CFIA - Program Code", "CFIA0", "All Programs", "All Program"],
    ["CFIA - AIRS Extension Code", "-", "Conditional / Mandatory", "Input OGD Extension code from AIRS."],
    ["CFIA - AIRS End Use", "-", "Conditional / Mandatory", "Enter the applicable AIRS End Use code. Refer to: https://inspection.canada.ca/en/importing-food-plants-animals/airs/end-use-codes"],
    ["CFIA - AIRS Miscellaneous", "-", "Optional", "Enter the applicable AIRS Miscellaneous code. Refer to: https://inspection.canada.ca/en/importing-food-plants-animals/airs/miscellaneous-codes"],
    ["CFIA - AIRS Registration Type", "-", "Optional", "Enter the applicable AIRS Registration Type. Refer to: https://inspection.canada.ca/en/importing-food-plants-animals/airs/registration-types"],
    ["CFIA - AIRS Registration Number", "-", "Optional", "Enter the applicable AIRS Registration Number as referenced on the supporting certificate or document."],

    # GAC (Global Affairs Canada)
    ["GAC (Global Affairs Canada)", "GAC0", "HS Ch. 61–63 (Textiles/Apparel), Steel", "TPL / Import Control monitoring (FA01–FA04)."],
    ["GAC - Program Code", "GAC0", "All Programs", "All Programs"],
    ["GAC - Free Trade Agreement Processing Code", "FA01 / FA02 / FA03 / FA04", "Textiles & Apparel", "FA01: TPL | FA02: Short Supply | FA03: De Minimis | FA04: 50% Debit"],
    ["GAC - Annex Code", "-", "Shipment-specific permits", "Provide full 14-digit EIPA Commodity Code (not required for GIP). Obtain codes at: http://www.international.gc.ca/controls-controles"],
    ["GAC - Exception Processes", "57", "Permit Application", "57 - Permit Application"],
    ["GAC - Compliance Statement", "FA01", "Declaration", "FA01 - Resident Importer Declaration"],
    ["GAC - Type of Component", "Y / N / FI / YA / FA / COM", "Component Breakdown", "Y: Active | N: Inactive | FI: Fibre | YA: Yarn | FA: Fabric | COM: Steel Component"],

    # HC (Health Canada)
    ["HC (Health Canada)", "HC01–HC13", "HS Ch. 30, 33, 95 (Toys/Cosmetics/Drugs)", "HC11 Consumer Products (HC31/HC37); HC05 Drugs; HC06 Medical Devices."],
    ["HC - Program Code", "HC01 to HC13", "All Health Canada Programs", "HC01: API | HC02: Blood | HC03: Cells/Tissues/Organs | HC04: Donor Semen | HC05: Human Drugs | HC06: Medical Devices | HC07: NHP | HC08: Vet Drugs | HC09: Controlled Substances | HC11: Consumer Products | HC12: Radiation Emitting | HC13: Pesticides (PMRA)"],
    ["HC - Commodity Type", "HC01 to HC45", "Program-specific classifications", "HC01–04: API/Blood/Donor | HC26–28: Cells/Tissues/Organs | HC05–10: Drugs/Clinical Trials | HC11–14: Med Devices Class 1–4 | HC15: NHP | HC16–17: Vet Drugs | HC18–25: Controlled/Precursors | HC29–37: Consumer Products/Cosmetics | HC40–45: Radiation Devices | HC38–39: Pest Control"],
    ["HC - UNDG", "-", "Dangerous Goods", "Enter 4-digit UNDG reference number. Include leading zeros where applicable."],
    ["HC - Intended Use", "HC01 to HC31", "Program-specific usage", "HC01: Human Therapeutic | HC02: Special Access | HC03: Investigational | HC04: Custom Made | HC05: Clinical Trial | HC06: Manufacture | HC07: R&D | HC08: Own Use | HC09/23/28: Resale | HC10–14: Vet Use/EDR | HC13: Industrial | HC15–20: Scientific/Agri/Processing/Food | HC21–27: Sale/Edu/Charity/Repair/Re-export | HC29–31: Other/Trade Show/Urgent Public Health"],
    ["HC - Compliance Statement", "HC01", "Applies to HC04", "HC01 - Processor Declaration"],
    ["HC - Product Identification Fields", "-", "Optional / Conditional", "Product Name, Brand Name, CAS Name, Model Number, Model Designation, GS1 GTIN, FDA Product Code (enter if required)."],
    ["HC - Exception Processes", "XH01 / XH02 / XH03 / XH04", "Program Exemptions", "XH01 (HC03): Lymphohematopoietic Cells/Organs | XH02 (HC06): Med Device Estab. License Exemption | XH03 (HC13): PMRA Scheduled | XH04 (HC13): PMRA Exempt"],
    ["HC - Type of Component", "Y / N / FI / YA / FA / COM", "Component Breakdown", "Y: Active | N: Inactive | FI: Fibre | YA: Yarn | FA: Fabric | COM: Steel Component"],

    # TC (Transport Canada)
    ["TC (Transport Canada)", "TC01–TC10", "HS Ch. 87, 4011 (Vehicles & Tires)", "TC01 Tires Program / TC02–TC10 Vehicles Programs."],
    ["TC - Program Code", "TC01 to TC10", "Tires & Vehicles", "TC01: Tires | TC02: FMVSS Std | TC03: FMVSS Case-By-Case | TC04: CMVSS App F (>2500/yr) | TC05: CMVSS App G (<2500/yr) | TC06: Returning Vehicles | TC07: Age Exemption (>15 yrs) | TC08: Unregulated | TC09: CMVSS Case-By-Case | TC10: Vehicles for Parts"],
    ["TC - Reason for Import", "TC01 to TC05", "Applies to TC01 (Tires)", "TC01: Sale | TC02: Export | TC03: Not Regulated | TC04: For Retread | TC05: Scrap Tire"],
    ["TC - Tire Specs (Class / Type / Size)", "TC01 to TC13", "Applies to TC01 (Tires)", "Class: TC01 New, TC02 Retreaded, TC03 Used | Type: TC04 On-Road, TC05 Off-Road | Size: TC06 (<14\") to TC13 (>19\")"],
    ["TC - Vehicle Class", "TC0109 to TC2050", "Vehicles Programs", "TC0801: Passenger Car | TC0702–0713: MPV/Motorhome/Ambulance | TC0109–0110: Bus | TC0211/1512/0340–0544: Motorcycles | TC1214–1314: Trailers | TC1416/2050: Trucks/Chassis | TC0917–1117: Snowmobiles | TC1618: Low Speed | TC0646/1948: 3-Wheel | TC2015: Work Vehicles"],
    ["TC - Vehicle Condition / Title / Status", "TC14 to TC19", "Vehicles Programs", "Condition: TC17 Normal Damage, TC18 Severe Damage | Title: TC14 Rebuilt, TC15 Salvage, TC16 Scrap, TC17 Clean | Status: TC18 Inadmissible, TC19 Admissible"],
    ["TC - Importer Language", "FR", "Optional", "FR - French"],
    ["TC - Compliance Statement", "TC01 to TC08", "Tires & Vehicles", "Tires (TC01): TC01/02 New/Retreaded, TC07/08 Used | Vehicles: TC03 Label Attached, TC04 Affirmation (TC10), TC05 Mfr Letter, TC06 Foreign Mfr Affirmation"],

    # DFO (Fisheries and Oceans Canada)
    ["DFO (Fisheries and Oceans Canada)", "DFO01–DFO03", "HS Ch. 03 / Live Aquatic", "Aquatic Biotechnology, Invasive Species, and Trade Tracking Programs."],
    ["DFO - Program Code", "DFO01 / DFO02 / DFO03", "Aquatic Programs", "DFO01: Aquatic Biotechnology | DFO02: Aquatic Invasive Species | DFO03: Trade Tracking (Fisheries Resource Mgmt)"],
    ["DFO - Intended Use", "FO01 to FO11", "Program-specific usage", "DFO01/03: FO01 Food, FO02 R&D, FO03 Specialty Chem, FO04 Env App, FO05 Ornamental, FO06 Edu, FO07 Other, FO11 Aquaculture | DFO02: FO06 Edu, FO08 Scientific, FO09 AIS Control"],
    ["DFO - Species & Text Fields", "-", "Free text (up to 256AN)", "Trademark Name, Common Name, Model Name, Genus/Species Name."],
    ["DFO - Life Stage & Gender", "FO01 to FO18", "Biological Details", "Life Stage: FO01 Propagate, FO02 Embryo, FO03 Juvenile, FO04 Adult, FO10 Dead (DFO02), FO18 Live (DFO02). (Note: Gender dropdown lists Life Stage values)."],
    ["DFO - Name of Commission", "FO13 to FO16", "Regional Fisheries", "FO13: ICCAT | FO14: IATTC | FO15: WCPFC | FO16: CCAMLR"],
    ["DFO - Genetic Modification", "FO19 / FO20 / FO01–FO12", "Biotechnology", "Indicator: FO19 Yes, FO20 No | Purpose: FO01 Growth, FO02 Disease Res, FO03 Shelf Life, FO04 Chem/Drug, FO05 Appearance, FO06 Nutrition, FO07 Lab Model, FO08 Stress Res, FO09 Metabolic, FO10 Dietary, FO11 Reproductive, FO12 Other"],
    ["DFO - Compliance & Processing", "FO01–FO06 / 12 / 804–807", "Facility & Slaughter", "Compliance: FO01 Edu, FO02 Research, FO03 Aquarium, FO04 Zoo, FO05 Federal Dept, FO06 Provincial Dept | Process: 12 Slaughter | Duration Type: 804 Day, 805 Hr, 806 Min, 807 Sec (Duration: up to 9AN)"],

    # NRCan (Natural Resources Canada)
    ["NRCan (Natural Resources Canada)", "NRCan01–03", "HS 8512, 8504, 8415, 8418 (Energy/Explosives/Diamonds)", "Office of Energy Efficiency, Explosives, and Rough Diamonds."],
    ["NRCan - Program Code", "NRCan01 / 02 / 03", "NRCan Programs", "NRCan01: Office of Energy Efficiency | NRCan02: Explosives | NRCan03: Rough Diamonds"],
    ["NRCan - UNDG", "-", "Dangerous Goods", "Enter 4-digit UNDG reference number. Include leading zeros where applicable."],
    ["NRCan - Commodity Type & Purpose", "NR01 to NR04", "OEE & Explosives", "Commodity: NR01 Not Regulated by OEE, NR02 Regulated by OEE, NR04 Not Regulated by Explosives | Purpose (NRCan01): NR01 Sale w/o Mod, NR02 Sale w/ Mod, NR03 Component of Export"],

    # ECCC (Environment and Climate Change Canada)
    ["ECCC (Environment and Climate Change Canada)", "ECCC01–07", "HS 8414, 8407–8408, Engines/Waste/Wildlife", "Waste Reduction, Ozone, Wildlife, and Vehicle/Engine Emissions."],
    ["ECCC - Program Code", "ECCC01 to ECCC07", "ECCC Programs", "ECCC01: Waste Reduction | ECCC02: Ozone/Halocarbons | ECCC03: Wildlife | ECCC04: On-Road Vehicles/Engines | ECCC05: Off-Road Diesel | ECCC06: Off-Road Small Spark-Ignition | ECCC07: Marine Spark-Ignition & Off-Road Rec Vehicles"],
    ["ECCC - Intended Use Code", "050.001–018 / 160.001–012", "Hazardous Waste (ECCC01)", "050.xxx: Hazardous waste disposal (Incineration, Landfill, Underground Injection, Surface Impoundment, Permanent Storage) | 160.xxx: Recycling/Recovery (Energy, Solvents, Organics, Metals, Acids/Bases, Catalysts, Used Oil)"],
    ["ECCC - Wildlife Purpose / Stage / Gender", "EC01–EC12 / FO01–FO18", "Wildlife Enforcement (ECCC03)", "Purpose: EC01 Commercial, EC02 Botanical, EC03 Scientific, EC04 Personal, EC05 Edu, EC06 Breeding, EC07 Zoo, EC08 Circus, EC09 Trophy, EC10 Medical, EC11 Reintroduction, EC12 Law Enforcement | Stage: FO01–04, FO10, FO18 | Gender: FO05–09, FO15"],
    ["ECCC - Vehicle & Engine Class", "EC05–EC46 / EC0A–EC0D", "Emissions (ECCC04–07)", "Vehicles: EC05–12 (On-Road Light/Heavy Duty), EC25–31 (Vessels, Snowmobiles, ATVs, UTVs, Off-Road Bikes) | Engines: EC14/34 (Heavy Duty), EC15–16/0A–0D (Off-Road Diesel/Large Spark), EC22–24 (Small Spark), EC44–46 (Inboard/Outboard/PWC)"],
    ["ECCC - Exception Processes", "XE01–XE99 / XE1N–XE4N", "Emissions Exemptions", "XE01: On-Road | XE05: NEM Auth | XE06: Bulk Reporting | XE07: Regulated Small Spark | XE1N–4N: Non-Commercial Import Exceptions (ECCC04–07) | XE99: Not Subject to Regulations"],
    ["ECCC - Alternative Engine Standard", "EC0E to EC0L", "Compression-Ignition (Comma-separated)", "EC0E: Emergency | EC0F: Hazardous Loc (<=200C) | EC0G/0L: Remote Power | EC0H: North Warning System | EC0I: Transport Refrigeration | EC0J: Outage Power | EC0K: Fire-Pump"],
    ["ECCC - Compliance Statement", "EC01–EC22 / ME01–ME11", "Emissions Declarations", "EC01/05/13/19: NEM | EC02/06/10/14/20: EPA Certified | EC03/08/11/15/21: Canada Unique | EC04/12/16/22: Incomplete | ME01–11 (ECCC05): Replacement engine & Evidence of conformity retention details"],
    ["ECCC - Regulated Goods & Component", "EC17–18 / Y, N, FI, YA, FA, COM", "Identification & Breakdown", "Regulated: EC17 Yes, EC18 No | Component: Y Active, N Inactive, FI Fibre, YA Yarn, FA Fabric, COM Steel"],

    # PHAC (Public Health Agency of Canada)
    ["PHAC (Public Health Agency of Canada)", "PHAC01", "HS 3002 / Pathogens & Toxins", "Human and Terrestrial Animal Pathogens & Biological Toxins."],
    ["PHAC - Program & UNDG", "PHAC01 / -", "Pathogens & Toxins", "Program: PHAC01 | UNDG: 4-digit UNDG reference number (include leading zeros)."],
    ["PHAC - Intended Use", "PH01 to PH06", "Pathogen Usage", "PH01: Educational | PH02: Diagnostic | PH03: Emergency | PH04: Quality Control | PH05: Research/Scientific | PH06: Resale"],
    ["PHAC - Commodity Type & Exception", "PH01–PH06 / XP01", "Risk Groups & Exemptions", "Commodity: PH01–04 Risk Groups 1–4 Pathogens, PH05 Biological Toxin, PH06 Inactivated Toxin | Exception: XP01 Exempt Pathogen/Toxin"],

    # CNSC (Canadian Nuclear Safety Commission)
    ["CNSC (Canadian Nuclear Safety Commission)", "CNSC01", "HS Ch. 2844–2846 / Radioactive", "Import Program (Nuclear Substances and Equipment)."],
    ["CNSC - Program & UNDG", "CNSC01 / -", "Nuclear Program", "Program: CNSC01 | UNDG: 4-digit UNDG reference number (include leading zeros)."],
    ["CNSC - Categorization", "C1 to C4", "Nuclear Categories", "C1: Nuclear Equipment | C2: Radiation Device | C3: Nuclear Substance | C4: Controlled Nuclear and Dual Use Substance"],
    ["CNSC - Chemical Specification", "Isotope Codes (e.g., Co-60, Cs-137)", "Applies to C2, C3", "Nuclide/isotope codes (e.g., Br-76..85, C-11..15, Ca-41..49, Cd-107..117m, Ce-134..144, Cf-246..254, Cl-36..38, Cm-242..250, Co-55..62m, Cr-49..51, Cs-123..139, Cu-60..244, Dy-157..166, Er-169..171, Es-253..255, Eu-152..156, F-18, Fe-52..60, Fm-254..256, Fr-221..223, Ga-66..72, Gd-148..162, Ge-66..77, H-3, Hf-181, Hg-194..203, Ho-166m, I-120..124, etc.)."],
]

# ---------------------------------------------------------------------------
# Helper Functions & IID Masterfile HS Code Scanner
# ---------------------------------------------------------------------------
def clean_str(val, default=""):
    if pd.isna(val) or val is None:
        return default
    s = str(val).strip()
    return default if s.lower() in ("nan", "none", "") else s

def clean_master_val(val):
    """Returns None if masterfile cell is empty, '-', or 'nan'."""
    s = clean_str(val, "")
    return None if s in ("", "-") else s

def format_4digit_code(val, default="0497"):
    s = re.sub(r"\D", "", clean_str(val, default))
    return s.zfill(4)[:4] if s else default

def format_hs_code(val):
    digits = re.sub(r"\D", "", clean_str(val))
    return digits.ljust(10, "0")[:10] if digits else ""

def extract_gst_bn9(importer_num):
    s = clean_str(importer_num)
    m = re.match(r"^(\d{9})", s)
    return m.group(1) if m else ""

def load_hs_masterfile(master_source) -> dict:
    """
    Scans IID MASTERFILE HSCODE.xlsx ('IID MASTER FILE HSCODE' sheet) and builds a
    normalized 10-digit HS Code lookup dictionary.
    Parses column headers with parenthetical sheet tags like:
      - AIRS Extension Code (CFIA)
      - AIRS End Use (CFIA)
      - Program Code (HC)
      - Commodity Type (HC)
      - Intended Use (HC)
      - Program Code (ECCC)
      - Intended Use Code (ECCC)
      - Identification of ECCC Regulated Goods (ECCC)
      - Related PGA Hints
    """
    if master_source is None:
        return {}

    try:
        xls = pd.ExcelFile(master_source)
        target_sheet = "IID MASTER FILE HSCODE" if "IID MASTER FILE HSCODE" in xls.sheet_names else xls.sheet_names[0]
        df_m = pd.read_excel(xls, sheet_name=target_sheet, dtype=str)
    except Exception:
        return {}

    lookup = {}
    for _, row in df_m.iterrows():
        hs_raw = clean_str(row.get("HS Code"))
        hs_10 = format_hs_code(hs_raw)
        if not hs_10:
            continue

        # Parse all columns dynamically using "(SHEET)" bracket notation
        agency_fields = {}
        for col_name in df_m.columns:
            m = re.search(r"^(.*?)\s*\(([A-Z]+)\)\s*$", str(col_name).strip())
            if m:
                field_label = m.group(1).strip()
                sheet_tag = m.group(2).strip().upper()
                val = clean_master_val(row.get(col_name))
                if val is not None:
                    agency_fields.setdefault(sheet_tag, {})[field_label] = val

        related_hints = clean_master_val(row.get("Related PGA Hints"))

        # Store first valid entry per HS Code (or enrich if subsequent row has more populated PGA fields)
        existing = lookup.get(hs_10)
        if existing is None or (not existing["agency_fields"] and agency_fields) or (not existing["related_hints"] and related_hints):
            lookup[hs_10] = {
                "hs_code": hs_10,
                "product_details": clean_master_val(row.get("Product details")),
                "agency_fields": agency_fields,
                "related_hints": related_hints,
            }

    return lookup


def evaluate_pga_rules(
    hs_code: str,
    description: str,
    invoice_no: str,
    line_no: int,
    item_row: dict,
    hs_master_lookup: dict = None,
):
    """
    1. Scans IID MASTERFILE HSCODE first for an exact 10-digit HS Code match.
    2. Transfers parenthetical sheet fields ((CFIA), (HC), (ECCC), etc.) and Related PGA Hints.
    3. Applies fallback chapter/keyword rules for agencies or HS codes not populated in the masterfile.
    Returns (triggered_dict, related_pga_hints_str).
    """
    triggered = {}
    desc_upper = description.upper()
    ch2 = hs_code[:2]
    ch4 = hs_code[:4]
    hints_list = []

    master_entry = (hs_master_lookup or {}).get(hs_code)

    if master_entry:
        # Capture Related PGA Hints directly from Masterfile if present
        if master_entry.get("related_hints"):
            hints_list = [h.strip() for h in master_entry["related_hints"].split(",") if h.strip()]

        af = master_entry.get("agency_fields", {})

        # --- Transfer (CFIA) Masterfile Details ---
        if "CFIA" in af or "CFIA" in hints_list:
            cfia_data = af.get("CFIA", {})
            airs_ext = cfia_data.get("AIRS Extension Code")
            airs_end = cfia_data.get("AIRS End Use")
            if airs_ext or airs_end:
                triggered["CFIA"] = [{
                    "Invoice Number": invoice_no,
                    "Line Number": line_no,
                    "Program Code": cfia_data.get("Program Code", "CFIA0"),
                    "AIRS Extension Code": airs_ext,
                    "AIRS End Use": airs_end or "46",
                    "AIRS Miscellaneous": cfia_data.get("AIRS Miscellaneous"),
                    "AIRS Registration Type": cfia_data.get("AIRS Registration Type"),
                    "AIRS Registration Number": cfia_data.get("AIRS Registration Number"),
                }]

        # --- Transfer (HC) Masterfile Details ---
        if "HC" in af or "HC" in hints_list:
            hc_data = af.get("HC", {})
            prog_hc = hc_data.get("Program Code")
            comm_hc = hc_data.get("Commodity Type")
            use_hc = hc_data.get("Intended Use")
            if prog_hc or comm_hc or use_hc or "HC" in hints_list:
                triggered["HC"] = [{
                    "Invoice Number": invoice_no,
                    "Line Number": line_no,
                    "Program Code": prog_hc or "HC11",
                    "Commodity Type": comm_hc or ("HC31" if ch2 == "95" else "HC37"),
                    "UNDG": item_row.get("UNDG"),
                    "Intended Use": use_hc or "HC08",
                    "Product Name": description[:70],
                }]

        # --- Transfer (ECCC) Masterfile Details ---
        if "ECCC" in af or "ECCC" in hints_list:
            eccc_data = af.get("ECCC", {})
            prog_eccc = eccc_data.get("Program Code")
            use_eccc = eccc_data.get("Intended Use Code")
            ident_eccc = eccc_data.get("Identification of ECCC Regulated Goods")
            if prog_eccc or use_eccc or ident_eccc or "ECCC" in hints_list:
                triggered["ECCC"] = [{
                    "Invoice Number": invoice_no,
                    "Line Number": line_no,
                    "Program Code": prog_eccc or "ECCC01",
                    "Intended Use Code": use_eccc or "01",
                    "Identification of ECCC Regulated Goods": ident_eccc or description[:50],
                }]

        # --- Transfer any other parenthetical agency columns in Masterfile (GAC, NRCAN, TC, DFO, PHAC, CNSC) ---
        for sheet_tag, fields_dict in af.items():
            if sheet_tag not in ("CFIA", "HC", "ECCC") and sheet_tag in SHEET_SCHEMAS:
                row_payload = {
                    "Invoice Number": invoice_no,
                    "Line Number": line_no,
                    "Program Code": fields_dict.get("Program Code", f"{sheet_tag}01"),
                }
                for k, v in fields_dict.items():
                    if k in SHEET_SCHEMAS[sheet_tag]["headers"]:
                        row_payload[k] = v
                triggered[sheet_tag] = [row_payload]

    # -----------------------------------------------------------------------
    # Fallback Rule Engine (fills agencies not already populated by Masterfile)
    # -----------------------------------------------------------------------
    # 1. CFIA fallback
    if "CFIA" not in triggered and (
        ch2 in [f"{i:02d}" for i in range(1, 25)] or ch2 == "44" or any(
            kw in desc_upper for kw in ["COFFEE", "NUTS", "WHEAT", "KETCHUP", "FOOD", "WOOD", "WOODEN"]
        )
    ):
        airs_ext = "710001" if ch4 == "0901" else ("003001" if ch2 == "44" else "710000")
        airs_end = "01" if ch2 == "44" else "46"
        triggered["CFIA"] = [{
            "Invoice Number": invoice_no,
            "Line Number": line_no,
            "Program Code": "CFIA0",
            "AIRS Extension Code": airs_ext,
            "AIRS End Use": airs_end,
            "AIRS Miscellaneous": None,
            "AIRS Registration Type": None,
            "AIRS Registration Number": None,
        }]

    # 2. ECCC fallback
    if "ECCC" not in triggered and (
        ch4 in ["8407", "8408", "8414"] or any(
            kw in desc_upper for kw in ["ENGINE", "VACUUM", "COMPRESSOR", "WASTE", "REFRIGERANT"]
        )
    ):
        triggered["ECCC"] = [{
            "Invoice Number": invoice_no,
            "Line Number": line_no,
            "Program Code": "ECCC01",
            "Intended Use Code": "01",
            "Identification of ECCC Regulated Goods": description[:50],
        }]

    # 3. GAC fallback
    if "GAC" not in triggered and (
        ch2 in ["61", "62", "63"] or any(
            kw in desc_upper for kw in ["SHIRT", "SWEATSHIRT", "COAT", "APPAREL", "TEXTILE", "CLOTHING"]
        )
    ):
        triggered["GAC"] = [{
            "Invoice Number": invoice_no,
            "Line Number": line_no,
            "Program Code": "GAC0",
            "Free Trade Agreement Processing Code": None,
            "GAC Annex Code": None,
            "Exception Processes": None,
            "Compliance Statement": "FA01",
            "Type of Component": "FA",
        }]

    # 4. HC fallback
    if "HC" not in triggered and (
        ch2 in ["30", "33", "95"] or any(
            kw in desc_upper for kw in ["TOY", "COSMETIC", "DRUG", "MEDICAL", "INFANT", "CHILDREN"]
        )
    ):
        commodity = "HC31" if ch2 == "95" or "TOY" in desc_upper else "HC37"
        triggered["HC"] = [{
            "Invoice Number": invoice_no,
            "Line Number": line_no,
            "Program Code": "HC11",
            "Commodity Type": commodity,
            "UNDG": item_row.get("UNDG"),
            "Intended Use": "HC08",
            "Product Name": description[:70],
        }]

    # 5. NRCAN fallback
    if "NRCAN" not in triggered and (
        ch4 in ["8512", "8539", "8415", "8418", "8504"] or any(
            kw in desc_upper for kw in ["LIGHT", "LAMP", "LED", "GU5.3", "MOTOR", "APPLIANCE"]
        )
    ):
        triggered["NRCAN"] = [{
            "Invoice Number": invoice_no,
            "Line Number": line_no,
            "Program Code": "NRCan01",
            "UNDG": item_row.get("UNDG"),
            "Commodity Type": "NR02",
            "Purpose": "NR01",
            "Product Name": description[:70],
        }]

    # 6. TC fallback
    if "TC" not in triggered and (
        ch2 == "87" or ch4 == "4011" or any(
            kw in desc_upper for kw in ["TIRE", "TYRE", "VEHICLE", "AUTOMOBILE", "MOTORCYCLE", "TRAILER"]
        )
    ):
        triggered["TC"] = [{
            "Invoice Number": invoice_no,
            "Line Number": line_no,
            "Program Code": "TC01",
            "Reason for Import": "TC01",
            "Brand Name": "GENERIC",
            "Compliance Statement": "TC01",
        }]

    # 7. CNSC fallback
    if "CNSC" not in triggered and (ch4 == "2844" or "RADIOACTIVE" in desc_upper or "ISOTOPE" in desc_upper):
        triggered["CNSC"] = [{
            "Invoice Number": invoice_no,
            "Line Number": line_no,
            "Program Code": "CNSC01",
            "UNDG": item_row.get("UNDG"),
        }]

    # 8. DFO fallback
    if "DFO" not in triggered and (ch2 == "03" and "LIVE" in desc_upper):
        triggered["DFO"] = [{
            "Invoice Number": invoice_no,
            "Line Number": line_no,
            "Program Code": "DFO01",
            "Life Stage": "FO04",
            "Genetic Modification Indicator": "FO20",
        }]

    # 9. PHAC fallback
    if "PHAC" not in triggered and (
        ch4 == "3002" and any(kw in desc_upper for kw in ["PATHOGEN", "TOXIN", "CULTURE", "VIRUS"])
    ):
        triggered["PHAC"] = [{
            "Invoice Number": invoice_no,
            "Line Number": line_no,
            "Program Code": "PHAC01",
            "UNDG": item_row.get("UNDG"),
            "Intended Use": "PH05",
            "Commodity Type": "PH01",
        }]

    # Merge masterfile Related PGA Hints + any triggered agencies
    combined_hints = []
    for h in hints_list + list(triggered.keys()):
        if h not in combined_hints:
            combined_hints.append(h)

    related_pga_hints_str = ", ".join(combined_hints) if combined_hints else None
    return triggered, related_pga_hints_str

# ---------------------------------------------------------------------------
# Core ETL Transformation Pipeline
# ---------------------------------------------------------------------------
def transform_cbsa_workbook(
    df_raw: pd.DataFrame,
    hs_master_lookup: dict = None,
    ccn_prefix: str = "8308",
    eta_str: str = "112220261022",
    inv_date_str: str = "11182026",
    ship_date_str: str = "11202026",
    awb_bol: str = "",
    cad_type: str = "AB",
    default_vfd: str = "13",
    default_freight: float = 0.0,
    include_broker: bool = False,
    broker_name: str = "Customs Broker Inc.",
    broker_account_sec: str = "12345",
):
    # Skip Row 0 if it contains schema/syntax spec strings (e.g., 'M, 1 N', 'O,1…8 AN')
    first_row_str = " ".join(str(v) for v in df_raw.iloc[0].values if pd.notna(v))
    if "1…" in first_row_str or "M," in first_row_str or "O," in first_row_str:
        df = df_raw.iloc[1:].copy().reset_index(drop=True)
    else:
        df = df_raw.copy().reset_index(drop=True)

    df = df.dropna(how="all").reset_index(drop=True)
    sheets_data = {name: [] for name in SHEET_SCHEMAS.keys()}

    df["_group_key"] = df["Order_number"].fillna(df["Reliable_tracking"]).astype(str).str.strip()
    grouped = df.groupby("_group_key", sort=False)

    for tx_idx, (order_id, group) in enumerate(grouped, start=1):
        first = group.iloc[0]

        tracking = clean_str(first.get("Reliable_tracking"), order_id)
        ccn = f"{ccn_prefix}{tracking}"[:25]
        invoice_no = clean_str(first.get("Order_number"), tracking)[:35]
        port_release = format_4digit_code(first.get("CBSA_Port_of_Release"), "0497")
        sub_loc = format_4digit_code(first.get("CBSA_Warehouse_Sub_Location_Code"), "4405")
        importer_num = clean_str(first.get("Importer_number"), "789682689RM0002")
        gst_bn9 = extract_gst_bn9(importer_num)
        shipment_type = clean_str(first.get("AutoCalc_Provincial_Rate"), "P").upper()
        if shipment_type not in ("C", "P"):
            shipment_type = "P"
        mode_transport = clean_str(first.get("Mode_of_transport"), "1")
        currency = clean_str(first.get("Currency_code"), "CAD").upper()
        inco_term = clean_str(first.get("Inco_term"), "DDP").upper()

        weights = pd.to_numeric(group["Parcel_item_weight"], errors="coerce").fillna(0.0)
        item_vals = pd.to_numeric(group["Total_value_of_item"], errors="coerce").fillna(0.0)
        qtys = pd.to_numeric(group["Quantity"], errors="coerce").fillna(1)

        total_weight = round(float(weights.sum()), 4)
        total_invoice_val = round(float(item_vals.sum()), 2)
        total_qty = int(qtys.sum())
        weight_uom = clean_str(first.get("Parcel_item_weight_UOM"), "KGM").upper()
        qty_uom = clean_str(first.get("Quantity_UOM"), "PK").upper()

        export_country = clean_str(first.get("Seller_country"), "CN").upper()[:2]
        export_state = clean_str(first.get("Seller_state"))[:2].upper() if export_country in ("US", "CA") else None
        ship_country = clean_str(first.get("Pickup_country"), export_country).upper()[:2]
        ship_state = clean_str(first.get("Pickup_state"))[:2].upper() if ship_country in ("US", "CA") else None

        # 1. DECLARATION Row
        sheets_data["DECLARATION"].append({
            "Transaction No.": tx_idx,
            "Cargo Control Number": ccn,
            "Message Function": 9,
            "Amendment Reason": None,
            "Port Of Release": port_release,
            "Sub Location": sub_loc,
            "Estimated Time Of Arrival (Mmddyyyyhhmm)": eta_str,
            "CAD Type": cad_type,
            "GST Registration Number": gst_bn9,
            "Shipment Type": shipment_type,
            "Mode Of Transport (1,2,6,7,8,9)": int(mode_transport) if mode_transport.isdigit() else 1,
            "Container Number": None,
            "AWB/BOL#": awb_bol if awb_bol else None,
            "Auto Generate CAD (Y/N)": "Y",
            "Auto Submit CAD (Y/N)": "N",
        })

        # 2. PARTIES Rows (VEN, ULC, IMP, optional CBR)
        seller_name = clean_str(first.get("Seller_name"), "Unknown Vendor")
        seller_country = clean_str(first.get("Seller_country"), "CN").upper()[:2]
        seller_state = clean_str(first.get("Seller_state"))[:2].upper() if seller_country in ("US", "CA") else None
        seller_phone = clean_str(first.get("Seller_phone_number"), "555-555-5555")
        seller_email = clean_str(first.get("Seller_email"), "email@email.com")

        sheets_data["PARTIES"].append({
            "Transaction No.": tx_idx,
            "Cargo Control Number": ccn,
            "Invoice Number": invoice_no,
            "Party Type": "VEN",
            "Party ID": clean_str(first.get("Seller_code")) or None,
            "Party Identifier": None,
            "Name": seller_name,
            "Address": clean_str(first.get("Seller_address"), "N/A"),
            "City": clean_str(first.get("Seller_city"), "N/A"),
            "State": seller_state,
            "Postal Code": clean_str(first.get("Seller_postal_code"), "000000"),
            "Country": seller_country,
            "Information Contact Name": seller_name,
            "Information Email": seller_email,
            "Information Fax": seller_phone,
            "Information Phone": seller_phone,
        })

        buyer_name = clean_str(first.get("Buyer_name"), "Unknown Consignee")
        buyer_country = clean_str(first.get("Buyer_country"), "CA").upper()[:2]
        buyer_prov = clean_str(first.get("Buyer_province"), "ON").upper()[:2]
        buyer_phone = clean_str(first.get("Buyer_phone_number"), "0000000000")
        buyer_email = clean_str(first.get("Buyer_email"), "email@email.com")

        sheets_data["PARTIES"].append({
            "Transaction No.": tx_idx,
            "Cargo Control Number": ccn,
            "Invoice Number": invoice_no,
            "Party Type": "ULC",
            "Party ID": clean_str(first.get("Buyer_code")) or None,
            "Party Identifier": None,
            "Name": buyer_name,
            "Address": clean_str(first.get("Buyer_address"), "N/A"),
            "City": clean_str(first.get("Buyer_city"), "N/A"),
            "State": buyer_prov,
            "Postal Code": clean_str(first.get("Buyer_postal_code"), "A1A1A1"),
            "Country": buyer_country,
            "Information Contact Name": buyer_name,
            "Information Email": buyer_email,
            "Information Fax": buyer_phone,
            "Information Phone": buyer_phone,
        })

        sheets_data["PARTIES"].append({
            "Transaction No.": tx_idx,
            "Cargo Control Number": ccn,
            "Invoice Number": invoice_no,
            "Party Type": "IMP",
            "Party ID": clean_str(first.get("Importer_party_id")) or None,
            "Party Identifier": importer_num,
            "Name": buyer_name,
            "Address": clean_str(first.get("Buyer_address"), "N/A"),
            "City": clean_str(first.get("Buyer_city"), "N/A"),
            "State": buyer_prov,
            "Postal Code": clean_str(first.get("Buyer_postal_code"), "A1A1A1"),
            "Country": buyer_country,
            "Information Contact Name": buyer_name,
            "Information Email": buyer_email,
            "Information Fax": buyer_phone,
            "Information Phone": buyer_phone,
        })

        if include_broker:
            sheets_data["PARTIES"].append({
                "Transaction No.": tx_idx,
                "Cargo Control Number": ccn,
                "Invoice Number": invoice_no,
                "Party Type": "CBR",
                "Party ID": None,
                "Party Identifier": broker_account_sec,
                "Name": broker_name,
                "Address": "Airport Cargo Complex",
                "City": "Mississauga",
                "State": "ON",
                "Postal Code": "L5P1B2",
                "Country": "CA",
                "Information Contact Name": broker_name,
                "Information Email": "customs@broker.ca",
                "Information Fax": "905-555-0100",
                "Information Phone": "905-555-0100",
            })

        # 3. INVOICES Row
        sheets_data["INVOICES"].append({
            "Transaction No.": tx_idx,
            "Cargo Control Number": ccn,
            "Invoice Number": invoice_no,
            "Invoice Date (Mmddyyyy)": inv_date_str,
            "Exportation Country": export_country,
            "Exportation State": export_state,
            "Direct Shipment Date (Mmddyyyy)": ship_date_str,
            "Direct Shipment Country": ship_country,
            "Direct Shipment State": ship_state,
            "Invoice Total Amount": total_invoice_val,
            "Total Addition": None,
            "Total Deduction": None,
            "Currency": currency,
            "Invoice Quantity": total_qty,
            "Invoice Quantity UOM": qty_uom,
            "Weight/Volume": total_weight,
            "Weight/Volume UOM": weight_uom,
            "Measured Attribute": "AAA",
            "US Exit Port": None,
            "Value For Duty Code": int(default_vfd) if str(default_vfd).isdigit() else 13,
            "Freight Charges": default_freight if default_freight > 0 else None,
        })

        # 4. ITEMS & PGA Rows
        for line_idx, (_, item) in enumerate(group.iterrows(), start=1):
            hs_code = format_hs_code(item.get("HS_code"))
            desc = clean_str(item.get("Goods_Description"), "GENERAL MERCHANDISE")
            item_wt = round(float(pd.to_numeric(item.get("Parcel_item_weight"), errors="coerce") or 0.0), 4)
            unit_price = round(float(pd.to_numeric(item.get("Unit_price"), errors="coerce") or 0.0), 2)
            goods_val = round(float(pd.to_numeric(item.get("Total_value_of_item"), errors="coerce") or 0.0), 2)
            item_qty = int(pd.to_numeric(item.get("Quantity"), errors="coerce") or 1)
            item_uom = clean_str(item.get("Quantity_UOM"), "PK").upper()
            coo = clean_str(item.get("Country_of_origin"), export_country).upper()[:2]
            ttc = clean_str(item.get("TARIFF_TREATMENT_CODE"), "02")

            pga_matches, related_pga_hints = evaluate_pga_rules(
                hs_code=hs_code,
                description=desc,
                invoice_no=invoice_no,
                line_no=line_idx,
                item_row=item.to_dict(),
                hs_master_lookup=hs_master_lookup,
            )

            sheets_data["ITEMS"].append({
                "Transaction Number": tx_idx,
                "Invoice Number": invoice_no,
                "Line Number": line_idx,
                "ProductID": clean_str(item.get("Product_part")) or None,
                "HS Code": hs_code,
                "Item Description": desc,
                "Tariff Treatment Code": ttc,
                "Weight/Quantity": item_wt,
                "Unit Price": unit_price,
                "Goods Total Value": goods_val,
                "Country Of Origin": coo,
                "State Of Origin": None,
                "No Hierarchy Quantity": item_qty,
                "No Hierarchy UOM": item_uom,
                "Shipping Mark Description": "NA",
                "Control Quantity": item_qty,
                "Control Quantity UOM": item_uom,
                "Trade Term Code": inco_term,
                "Remission Currency": currency,
                "Related PGA Hints": related_pga_hints,
            })

            for agency, pga_rows in pga_matches.items():
                sheets_data[agency].extend(pga_rows)

    return sheets_data

# ---------------------------------------------------------------------------
# Styled 15-Sheet Excel Workbook Generator
# ---------------------------------------------------------------------------
def build_excel_bytes(sheets_data: dict) -> bytes:
    wb = openpyxl.Workbook()
    wb.remove(wb.active)

    font_mandatory = Font(name="Calibri", size=9, italic=True, color="9C0006")
    fill_mandatory = PatternFill(start_color="FFC7CE", end_color="FFC7CE", fill_type="solid")

    font_header = Font(name="Calibri", size=10, bold=True, color="FFFFFF")
    fill_header = PatternFill(start_color="1F4E78", end_color="1F4E78", fill_type="solid")

    fill_zebra = PatternFill(start_color="F9FAFC", end_color="F9FAFC", fill_type="solid")
    thin_border = Border(
        left=Side(style="thin", color="D9D9D9"),
        right=Side(style="thin", color="D9D9D9"),
        top=Side(style="thin", color="D9D9D9"),
        bottom=Side(style="thin", color="D9D9D9"),
    )

    for sheet_name in ORDERED_OUTPUT_SHEETS:
        ws = wb.create_sheet(title=sheet_name)

        if sheet_name == "ReadMe":
            for r_idx, row in enumerate(README_ROWS, start=1):
                for c_idx, val in enumerate(row, start=1):
                    cell = ws.cell(r_idx, c_idx, val)
                    cell.border = thin_border
                    if r_idx == 1:
                        cell.font = font_header
                        cell.fill = fill_header
            ws.freeze_panes = "A2"

        elif sheet_name == "PGA Guidelines":
            for r_idx, row in enumerate(PGA_GUIDELINES_ROWS, start=1):
                for c_idx, val in enumerate(row, start=1):
                    cell = ws.cell(r_idx, c_idx, val)
                    cell.border = thin_border
                    if r_idx == 1:
                        cell.font = font_header
                        cell.fill = fill_header
            ws.freeze_panes = "A2"

        else:
            schema = SHEET_SCHEMAS[sheet_name]
            mand_flags = schema["mandatory"]
            headers = schema["headers"]
            records = sheets_data.get(sheet_name, [])

            for c_idx, flag in enumerate(mand_flags, start=1):
                cell = ws.cell(1, c_idx, flag)
                if flag == "Mandatory":
                    cell.font = font_mandatory
                    cell.fill = fill_mandatory
                    cell.alignment = Alignment(horizontal="center")

            for c_idx, h in enumerate(headers, start=1):
                cell = ws.cell(2, c_idx, h)
                cell.font = font_header
                cell.fill = fill_header
                cell.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
                cell.border = thin_border

            for r_offset, rec in enumerate(records):
                r_idx = 3 + r_offset
                for c_idx, h in enumerate(headers, start=1):
                    val = rec.get(h, None)
                    cell = ws.cell(r_idx, c_idx, val)
                    cell.border = thin_border
                    if r_offset % 2 == 1:
                        cell.fill = fill_zebra

            ws.freeze_panes = "A3"

        for col in ws.columns:
            max_len = 0
            col_letter = get_column_letter(col[0].column)
            for cell in col:
                if cell.value is not None:
                    max_len = max(max_len, len(str(cell.value)))
            ws.column_dimensions[col_letter].width = min(max(max_len + 4, 14), 42)

    output = io.BytesIO()
    wb.save(output)
    return output.getvalue()

# ---------------------------------------------------------------------------
# Entry Point Called by app.py -> "iiddeclarationupload": iiddeclarationupload.run
# ---------------------------------------------------------------------------
def run():
    st.title("🍁 IID DECLARATION BULK UPLOAD GENERATOR")
    st.info(
        "Upload a flattened logistics manifest (`RLBE_*.xlsx`) and optional `IID MASTERFILE HSCODE.xlsx` "
        "to generate a compliant **15-sheet CBSA CARM / SWI Bulk Upload** workbook with automated PGA lookup & routing."
    )

    with st.expander("⚙️ Declaration Header Defaults & Optional Broker Settings", expanded=False):
        c1, c2, c3, c4 = st.columns(4)
        with c1:
            ccn_prefix = st.text_input("Carrier Code / CCN Prefix", value="8308", max_chars=12, key="iid_ccn_prefix")
            awb_bol = st.text_input("Master AWB / BOL #", value="", key="iid_awb_bol")
        with c2:
            eta_str = st.text_input("Estimated Time of Arrival (MMDDYYYYHHMM)", value="112220261022", key="iid_eta")
            inv_date_str = st.text_input("Invoice Date (MMDDYYYY)", value="11182026", key="iid_inv_date")
        with c3:
            ship_date_str = st.text_input("Direct Shipment Date (MMDDYYYY)", value="11202026", key="iid_ship_date")
            cad_type = st.selectbox("CAD Type", ["AB", "LV"], index=0, key="iid_cad_type")
        with c4:
            default_vfd = st.text_input("Value For Duty Code", value="13", key="iid_vfd")
            default_freight = st.number_input("Default Freight Charges (CAD)", min_value=0.0, value=50.0, step=5.0, key="iid_freight")

        st.divider()
        b1, b2, b3 = st.columns([1, 2, 2])
        with b1:
            include_broker = st.checkbox("Auto-append CBR Party", value=False, key="iid_inc_broker")
        with b2:
            broker_name = st.text_input("Broker Legal Name", value="CBSA Licensed Broker Inc.", disabled=not include_broker, key="iid_broker_name")
        with b3:
            broker_account_sec = st.text_input("Broker Account Security #", value="12345", disabled=not include_broker, key="iid_broker_sec")

    u1, u2 = st.columns(2)
    with u1:
        uploaded_file = st.file_uploader(
            "1️⃣ Upload Flattened Source Excel File (`RLBE_*.xlsx`)",
            type=["xlsx"],
            key="iid_source_uploader",
        )
    with u2:
        uploaded_master = st.file_uploader(
            "2️⃣ Upload IID Masterfile HS Code (`IID MASTERFILE HSCODE.xlsx`) ",
            type=["xlsx"],
            key="iid_master_uploader",
            help="Scans HS Codes and transfers (CFIA), (HC), (ECCC) fields and Related PGA Hints before generating output. https://reliablelogistics.sharepoint.com/:x:/s/Customs/cQoI8i_pzv1_RrfSck_lMfTcEgUD2Xe8mUGmdOwb1wmj2hPBMQ",
        )

    # Load Masterfile either from uploader or local workspace file if present
    hs_master_lookup = {}
    if uploaded_master is not None:
        hs_master_lookup = load_hs_masterfile(uploaded_master)
        st.caption(f"✅ Loaded Masterfile from upload: **{len(hs_master_lookup)}** unique HS Code mappings active.")
    else:
        for candidate_path in ["IID MASTERFILE HSCODE.xlsx", os.path.join("data", "IID MASTERFILE HSCODE.xlsx")]:
            if os.path.exists(candidate_path):
                hs_master_lookup = load_hs_masterfile(candidate_path)
                st.caption(f"✅ Auto-loaded local `{candidate_path}`: **{len(hs_master_lookup)}** unique HS Code mappings active.")
                break

    if uploaded_file is not None:
        try:
            df_source = pd.read_excel(uploaded_file, sheet_name=0, dtype=str)
            st.success(f"Loaded `{uploaded_file.name}` ({len(df_source)} raw rows, {len(df_source.columns)} columns).")

            sheets_data = transform_cbsa_workbook(
                df_raw=df_source,
                hs_master_lookup=hs_master_lookup,
                ccn_prefix=ccn_prefix,
                eta_str=eta_str,
                inv_date_str=inv_date_str,
                ship_date_str=ship_date_str,
                awb_bol=awb_bol,
                cad_type=cad_type,
                default_vfd=default_vfd,
                default_freight=default_freight,
                include_broker=include_broker,
                broker_name=broker_name,
                broker_account_sec=broker_account_sec,
            )

            col1, col2, col3, col4, col5 = st.columns(5)
            col1.metric("Declarations", len(sheets_data["DECLARATION"]))
            col2.metric("Parties (VEN/ULC/IMP)", len(sheets_data["PARTIES"]))
            col3.metric("Invoices", len(sheets_data["INVOICES"]))
            col4.metric("Line Items", len(sheets_data["ITEMS"]))
            total_pga_rows = sum(
                len(sheets_data[ag]) for ag in ["CFIA", "CNSC", "DFO", "ECCC", "GAC", "HC", "NRCAN", "PHAC", "TC"]
            )
            col5.metric("Triggered PGA Rows", total_pga_rows)

            excel_bytes = build_excel_bytes(sheets_data)
            out_filename = f"CBSA_Bulk_Upload_{datetime.now().strftime('%Y%m%d_%H%M%S')}.xlsx"
            st.download_button(
                label="📥 Download 15-Sheet CBSA Bulk Upload Workbook (.xlsx)",
                data=excel_bytes,
                file_name=out_filename,
                mime="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet",
                type="primary",
                key="iid_download_btn",
            )

            st.subheader("Interactive 15-Sheet Workbook Preview")
            tabs = st.tabs(ORDERED_OUTPUT_SHEETS)
            for tab, sheet_name in zip(tabs, ORDERED_OUTPUT_SHEETS):
                with tab:
                    if sheet_name == "ReadMe":
                        st.dataframe(pd.DataFrame(README_ROWS[1:], columns=README_ROWS[0]), use_container_width=True)
                    elif sheet_name == "PGA Guidelines":
                        st.dataframe(pd.DataFrame(PGA_GUIDELINES_ROWS[1:], columns=PGA_GUIDELINES_ROWS[0]), use_container_width=True)
                    else:
                        cols = SHEET_SCHEMAS[sheet_name]["headers"]
                        rows = sheets_data.get(sheet_name, [])
                        df_preview = pd.DataFrame(rows, columns=cols) if rows else pd.DataFrame(columns=cols)
                        st.caption(f"Sheet: **{sheet_name}** | Rows populated: **{len(df_preview)}**")
                        st.dataframe(df_preview, use_container_width=True)

        except Exception as e:
            st.error(f"Error processing workbook: {e}")


if __name__ == "__main__":
    st.set_page_config(
        page_title="CBSA Automated Multi-Sheet Declaration & PGA Generator",
        page_icon="🍁",
        layout="wide",
    )
    run()