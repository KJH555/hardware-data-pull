import os, shutil, tempfile
import gc

project_dir = os.path.dirname(os.path.abspath(__file__))

project_temp_dir = os.path.join(project_dir, 'temp')
os.makedirs(project_temp_dir, exist_ok=True)

os.environ['TMPDIR'] = project_temp_dir
os.environ['TEMP'] = project_temp_dir
os.environ['TMP'] = project_temp_dir

import pandas as pd
import numpy as np
import fitz
import camelot
import re

# remove invalid certs
remove = pd.read_excel("Certificate Report Details Remove.xlsx", skiprows=2)
add = pd.read_excel("Certificate Report Details Add.xlsx", skiprows=2)
base = pd.read_excel("Certificate Report Details.xlsx", skiprows=2)

for pdf_path in remove['Filename'].dropna().astype(str):
    if os.path.exists(pdf_path):
        os.remove(pdf_path)

# user option for all or new certs
while True:
    print("\nChoose an option:")
    print("1. Extract all certificates")
    print("2. Extract new certificates")
    print("3. Quit")

    choice = str(input("Enter your choice: "))

    if choice == "1":
        userOption = "all"
        print("")
        break
    elif choice == "2":
        userOption = "new"
        if len(add) == 0:
            print("No new certificates to process.")
            exit()
        print("")
        # get previous certs
        current = pd.read_excel("Extracts.xlsx", sheet_name='Certificate Extracts')
        break
    elif choice == "3":
        print("Exiting...")
        exit()
    else:
        print("Invalid choice. Please try again.")

# Define the folder containing PDFs
pdf_folder = 'pdf'

# List to hold extracted data
extract = []
hardwareReport = []
reportCert = []
remove_pdf = []

reportMissingCount = 0

# Functions
def make_unique(columns):
    seen = {}
    result = []
    for col in columns:
        col_lower = str(col).lower()  # ensure string and lowercase
        if col_lower in seen:
            seen[col_lower] += 1
            new_col = f"{col_lower}.{seen[col_lower]}"
        else:
            seen[col_lower] = 0
            new_col = col_lower
        result.append(new_col)
    return result

def split_end(sentence, prefixes):
    words = sentence.split()
    result = []
    start = 0

    for i, word in enumerate(words):
        if any(word.lower().startswith(p.lower()) for p in prefixes):
            chunk = " ".join(words[start:i+1])
            if chunk:
                result.append(chunk)
            start = i + 1

    if start < len(words):
        remaining = " ".join(words[start:])
        if remaining:
            result.append(remaining)

    if not result:
        return [sentence]

    return result

def split_start(sentence, prefixes):
    words = sentence.split()
    result = []
    start = 0
    
    for i, word in enumerate(words):
        if any(word.lower().startswith(p.lower()) for p in prefixes):
            if start < i:
                chunk = " ".join(words[start:i])
                if chunk:
                    result.append(chunk)
            start = i
    
    if start < len(words):
        chunk = " ".join(words[start:])
        if chunk:
            result.append(chunk)
    
    if not result:
        return [sentence]
    
    return result

def split_psb(sentence):
    words = sentence.split()
    result = []
    start = 0
    prefix = "719"

    for i, word in enumerate(words):
        if word.startswith(prefix):
            if i > 0 and words[i - 1].lower() == "psb":
                chunk = " ".join(words[start:i + 1])
                result.append(chunk)
                start = i + 1
            else:
                if start < i:
                    chunk = " ".join(words[start:i])
                    result.append(chunk)
                start = i 

    if start < len(words):
        chunk = " ".join(words[start:])
        result.append(chunk)

    return [c for c in result if c]

def extract_and_remove(text):
    extracted = None
    modified = text

    lower_text = text.lower()
    for keyword, marker in split_markers.items():
        if lower_text.startswith(keyword):
            match = re.search(re.escape(marker), text, flags=re.IGNORECASE)
            if match:
                extracted = text[:match.start()]
                modified = text[match.start():].lstrip()
            return pd.Series([extracted, modified])

    return pd.Series([extracted, modified])

# extract details from text
i = 0
for filename in os.listdir(pdf_folder):
    if filename.lower().endswith('.pdf'):
        i += 1
        pdf_path = os.path.join(pdf_folder, filename)

        if choice == "2" and pdf_path in current['Filename'].values:
            print(f"Skipping {i}/{len(os.listdir(pdf_folder))}: {pdf_path} (previously processed)")
            continue

        try:
            with fitz.open(pdf_path) as doc:
                #main
                all_blocks = []
                all_text = ""
                page_texts = []

                # parse all text
                for page_num, page in enumerate(doc):
                    page_blocks = page.get_text("dict")["blocks"]
                    all_blocks.extend(page_blocks)

                    page_text = ""
                    for block in page_blocks:
                        for line in block.get("lines", []):
                            for span in line.get("spans", []):
                                page_text += span.get("text", "") + " "
                    page_text = page_text.strip()
                    page_texts.append(page_text)
                    all_text += page_text + "\n\n"
                del page_blocks

                # Extract from first page
                first_page = doc[0]
                page_blocks = first_page.get_text("dict")["blocks"]
                block_text = ""
                for block in page_blocks:
                    for line in block.get("lines", []):
                        for span in line.get("spans", []):
                            block_text += span.get("text", "") + " "
                block_text = block_text.strip()
                del first_page

                # Extract from last page
                last_page = doc[-1]
                blocks = last_page.get_text("dict")["blocks"]
                last_block_text = ""
                for block in blocks:
                    for line in block.get("lines", []):
                        for span in line.get("spans", []):
                            last_block_text += span["text"] + " "
                del last_page

                # Extract from tables
                tables = camelot.read_pdf(pdf_path, pages='all', flavor='lattice', strip_text="\n")
                print(f"{len(tables)} tables found in {pdf_path}")

                # Extract COC Number
                coc_match = re.search(r"No\.\s*(.*?)\s*Initial", block_text, re.IGNORECASE)
                coc = coc_match.group(1).strip() if coc_match else page_blocks[1]["lines"][0]["spans"][0]["text"][4:]
                coc = coc.replace('Rev .', 'Rev.').strip()

                # Extract Initial COC Number
                initial_coc_match = re.findall(r'Initial No\..*?(?=Page)', block_text)
                initial_coc = initial_coc_match[0].replace("Initial No.", "").replace(":", "").strip() if initial_coc_match else ""
                initial_coc = initial_coc.replace('Rev .', 'Rev.').strip()

                # Extract Replacement history
                match = re.search(r'(?<=Replacement History: Predecessor Certificate).*', last_block_text)
                replacements = match.group().strip() if match else ""

                history = replacements.replace("(Issue Date)", "").strip()
                history = re.sub(r' \([^)]+\)', ';', history)
                history = history[:-1] if history.endswith(';') else history

                #if initial coc missing, get from history
                if initial_coc == "-" and history != "":
                    initial_coc = history.split(';')[0].strip()

                # Extract Initial Issue Date
                if replacements == "":
                    issue_date = ""
                else:
                    #get first issue date if on history
                    matches = re.findall(r"\((.*?)\)", replacements)
                    issue_date = matches[1] if matches else ""

                # Extract Product details
                start_words = ["Product Detail:", "Product Details:", "Product Deatils:", "Product Detail(s):", "Product"]
                stop_words = ["Standard", "Refer To", "Test Report", "CERTIFICATE", "Replacement", "Hardware", "Product"]

                # Join them into a regex pattern, escaped and joined with OR (|)
                start_pattern = "|".join([re.escape(word) for word in start_words])
                stop_pattern = "|".join([re.escape(word) for word in stop_words])

                pattern = rf"({start_pattern})\s*(.*?)(?=\s*(?:{stop_pattern})|\s*$)"
                matches = re.findall(pattern, all_text, re.IGNORECASE | re.DOTALL)

                # Extract the start words and matched content
                start_words_found = []
                matched_texts = []

                for start, text in matches:
                    start_words_found.append(start.strip())
                    matched_texts.append(text.strip())

                product_details = " ".join(matched_texts)

                # Extract Integrity value from tables
                integrity_list = []

                target_columns = ['integrity(mins)', 'integrity', 'integrity (mins)']

                for table in tables:
                    df = table.df
                    found_header = False

                    row_index = 0
                    while row_index < len(df) and not found_header:
                        # Lowercase the row values to match case-insensitively (optional)
                        current_header = df.iloc[row_index].str.lower()
                        
                        # Check if any value in target_columns is in the current row
                        if any(col.lower() in current_header.values for col in target_columns):
                            # Use this row as header
                            new_columns = make_unique(current_header)
                            df.columns = new_columns

                            columns_to_rename = {col: 'integrity' for col in df.columns if col.lower() in [x.lower() for x in target_columns]}
                            # Rename those columns to 'integrity'
                            df.rename(columns=columns_to_rename, inplace=True)
                            
                            # Remove all rows above and including the header row
                            df = df.iloc[row_index+1:].reset_index(drop=True)
                            integrity_list.extend(df['integrity'].tolist())
                            
                            found_header = True
                        else:
                            row_index += 1

                    if row_index == len(df):
                        print("No integrity header found for ", pdf_path)

                # Extract Integrity value from text
                matches = re.findall(r'Integrity:\s*(.*?)\s*min', all_text)
                integrity_list.extend(matches)
                unique_matches = list(dict.fromkeys(m.strip() for m in integrity_list))  # preserves order and removes duplicates
                integrity = '; '.join(unique_matches) if unique_matches else '' 
                integrity = integrity.replace('mins', 'min').replace('min', '').strip()

                # Extract hardware table
                hardware_report_list = pd.DataFrame([])

                for table in tables:
                    df = pd.DataFrame({col[0]: col[1:] for col in table.df.values.T})
                    if any(df.columns.str.contains(r'hardware', case=False, regex=True)):
                        hardware_report_list = pd.concat([hardware_report_list, df], ignore_index=True)

                hardware_report_list = hardware_report_list.apply(lambda x: x.str.strip() if x.dtype == "object" else x)
                hardware_report_list.replace(['', 'nan', 'NaN', 'N/A', 'n/a', 'None'], pd.NA, inplace=True)

                if len(hardware_report_list) > 0:
                    print(f"Hardware table found in {pdf_path}: {coc}")
                    hardware_report_list = hardware_report_list.ffill()
                    hardware_report_list['Certificate'] = coc
                    hardware_report_list.columns = ['Test Report/Assessment Report/Opinion Letter' if col.lower() == 'test report/assessment report/opinion letter' else col for col in hardware_report_list.columns]
                    hardwareReport.append(hardware_report_list)

                # Extract Materials
                keywords = ["aluminium", "stainless steel", "galvanized steel", "steel", "copper", "metal", "iron",
                            "glass tape", "glass", "timber", "composite", "glasswool", "wool"]
                pattern = re.compile(r'\b(' + '|'.join(re.escape(m) for m in keywords) + r')\b', re.IGNORECASE)
                matches = pattern.findall(product_details)

                #remove glass tapes
                matches = [match for match in matches if match.lower() != 'glass tape']
                materials = '; '.join(sorted(set(match.lower() for match in matches)))

                # Extract Reports
                test_report_data = []

                report_matches = re.findall(
                    r"(?:Reports:|Report:|Test Report\(s\)|Test Report \(s\)).*?(?:Valid until|Replacement|Product Details|Model\(s\)|Fire Rating|Page|Notes|Note|The|For|\(1\)|CERTIFICATE OF CONFORMITY|$)",
                    all_text,
                    flags=re.DOTALL
                )

                concatenated_reports = " | ".join([match.strip() for match in report_matches])

                if not concatenated_reports:
                    concatenated_reports = ""
                    print("No 'Test Report(s)' matches found.")
                elif re.search(r"standard", concatenated_reports, re.IGNORECASE):
                    concatenated_reports = ""
                    print("Extract from table.")
                else:
                    concatenated_reports = concatenated_reports.replace("Test Reports:", "").strip()
                    concatenated_reports = concatenated_reports.replace("Reports:" , "").strip()
                    concatenated_reports = concatenated_reports.replace("Report:" , "").strip()
                    concatenated_reports = concatenated_reports.replace("Test Report (s)" , "").strip()
                    concatenated_reports = concatenated_reports.replace("Test Report(s)" , "").strip()
                    concatenated_reports = concatenated_reports.replace("Valid until" , "").strip()
                    concatenated_reports = concatenated_reports.replace("Replacement" , "").strip()
                    concatenated_reports = concatenated_reports.replace("Product Details" , "").strip()
                    concatenated_reports = concatenated_reports.replace("Fire Rating" , "").strip()
                    concatenated_reports = concatenated_reports.replace("Page" , "").strip()
                    concatenated_reports = concatenated_reports.replace("Notes" , "").strip()
                    concatenated_reports = concatenated_reports.replace("Note" , "").strip()
                    concatenated_reports = concatenated_reports.replace("(1)" , "").strip()
                    concatenated_reports = concatenated_reports.replace("CERTIFICATE OF CONFORMITY" , "").strip()
                    concatenated_reports = concatenated_reports.replace("Refer to following page(s)" , "").strip()
                    concatenated_reports = concatenated_reports.replace("Refer to following pages" , "").strip()
                    concatenated_reports = concatenated_reports.replace("Refer to following page" , "").strip()
                    concatenated_reports = concatenated_reports.replace("Refer to the following page" , "").strip()
                    concatenated_reports = concatenated_reports.replace("Refer to folllowing pages" , "").strip()
                    concatenated_reports = concatenated_reports.replace("with Corrigendum Letter" , "").strip()
                    concatenated_reports = concatenated_reports.replace(":" , "").strip()
                    concatenated_reports = concatenated_reports.replace("No." , "").strip()
                    concatenated_reports = concatenated_reports.replace("For" , "").strip()
                    concatenated_reports = concatenated_reports.replace("the" , "").strip()
                    concatenated_reports = concatenated_reports.replace("The" , "").strip()
                    concatenated_reports = re.sub(r'\[.*?\]', '', concatenated_reports).strip()
                    concatenated_reports = re.sub(r'\(.*?\)', '', concatenated_reports).strip()
                    concatenated_reports = concatenated_reports.replace("\n" , " ").strip()
                    concatenated_reports = concatenated_reports.replace("|" , "").strip()
                    concatenated_reports = concatenated_reports.replace("*" , "").strip()
                    concatenated_reports = concatenated_reports.replace("- " , "-").strip()
                    concatenated_reports = concatenated_reports.replace("dated" , "").strip()
                    concatenated_reports = re.sub(r'\b\d{2}-\d{2}-\d{4}\b', '', concatenated_reports).strip()
                    concatenated_reports = re.sub(r'\b\d{4}-\d{2}-\d{2}\b', '', concatenated_reports).strip()
                    concatenated_reports = re.sub(r'\b\d{2}-[a-z]{3}-\d{4}\b', '', concatenated_reports, flags=re.IGNORECASE).strip()
                    concatenated_reports = re.sub(r'\b\d{2}\s[a-z]{3}\s\d{4}\b', '', concatenated_reports, flags=re.IGNORECASE).strip()
                    concatenated_reports = re.sub(r'\b\d{1}\s[a-z]{3}\s\d{4}\b', '', concatenated_reports, flags=re.IGNORECASE).strip()
                    concatenated_reports = re.sub(r'\s+', ' ', concatenated_reports).strip()

                if concatenated_reports == "":
                    testReport = pd.DataFrame(columns=['Certificate', 'test report'])
                else:
                    test_report_data.append({
                        'Certificate': coc,
                        'test report': concatenated_reports
                    })
                    testReport = pd.DataFrame(test_report_data)

                ## Clean test report data
                start_keywords = ['BRE', 'CB test', 'Vds test', 'BRE global test', 'York EMC Services test',
                    'TÜV SÜD', 'TUV SUD', 'TÜV SÜD Rheinland', 'TUV SUD Rheinland', 'TÜV SÜD Thailand', 'TUV SUD Thailand',
                    'warringtonfire', 'WARRES', 'BRANZ' 'SIRIM', 'SETSCO', 'VIPAC', 'FIRES', 'CSIRO', 'Efectis' 'Intertek', 'Tecnalia',
                    'UL', 'DMT', 'LPC', 'MPA', 'ITB', 'IP', 'BSI', 'PTS S', 'BMA', 'BRE', 'EUF', 'EWFA', 'EWA', 'Exova', 'Model'
                ]
                #put in both for standalone report id
                #start of report id
                first_keyword_prefix = ['25S000', '30S000', 'S08', '54S0', '55S0', 'Applus']
                #end of report id
                last_keyword_prefix = ['719', '25S000', '30S000', 'S08', '54S0', '55S0']
                
                delimiters = [',', ' &', ' and']
                split_markers = {
                    'psb review': '719',
                    'psb assess': '719',
                    'psb test': '719',
                    'psb classification': '719',
                    'psb supplemental letter': '719',
                    'tüv süd psb review': '719',
                    'tüv süd psb assess': '719',
                    'tüv süd psb test': '719',
                    'tüv süd psb classification': '719',
                    'tüv süd psb validity letter': '719',
                    'tüv süd psb supplemental letter': '719',
                    'tüv süd psb supplementary letter': '719',
                    'warringtonfire': 'WF',
                    'bre test reports': 'TE-',
                    'emirates safety lab': 'ESL',
                }

                # Split the column based on the keywords
                pattern = r'(?<=\s)(?=\b(?:' + '|'.join(map(re.escape, start_keywords)) + r')\b)'
                testReport['test report'] = testReport['test report'].apply(lambda x: re.split(pattern, x, flags=re.IGNORECASE))
                testReport = testReport.explode('test report').reset_index(drop=True)
                
                #Extract report from table
                report_table_list = pd.DataFrame([])

                for table in tables:
                    df = pd.DataFrame({col[0]: col[1:] for col in table.df.values.T})
                    #has report but not hardware table
                    if ~df.columns.str.contains(r'hardware', case=False, regex=True).any() and df.columns.str.contains(r'report', case=False, regex=True).any():
                        page_num = table.page
                        
                        table_area = table._bbox
                        stream_tables = camelot.read_pdf(
                            pdf_path,
                            pages=str(page_num),
                            flavor="stream",
                            table_areas=[",".join(map(str, table_area))]  # convert coords to comma-separated string
                        )
                        
                        for s_table in stream_tables:
                            s_df = pd.DataFrame({col[0]: col[1:] for col in s_table.df.values.T})

                            if any(s_df.columns.str.contains(r'report', case=False, regex=True)):
                                columns_to_rename = {col: 'test report' for col in s_df.columns if re.search(r"report", col, re.IGNORECASE)}
                                s_df.rename(columns=columns_to_rename, inplace=True)
                                s_df['Certificate'] = coc
                                s_df = s_df[['Certificate', 'test report']]
                                report_table_list = pd.concat([report_table_list, s_df], ignore_index=True)
                
                # Further clean test report data
                if len(hardwareReport) > 0:
                    hardware_table_list = hardwareReport.copy()
                    hardware_table_list = pd.concat(hardware_table_list, ignore_index=True)
                    hardware_table_list = hardware_table_list.rename(columns={'Test Report/Assessment Report/Opinion Letter': 'test report'})
                    hardware_table_list = hardware_table_list[['Certificate', 'test report']]
                    testReport = pd.concat([testReport, hardware_table_list, report_table_list], ignore_index=True)
                else:
                    testReport = pd.concat([testReport, report_table_list], ignore_index=True)

                #Split based on delimiters
                for delim in delimiters:
                    testReport['test report'] = testReport['test report'].apply(lambda x: re.split(rf'\s*{re.escape(delim)}\s*', x))
                    testReport = testReport.explode('test report').reset_index(drop=True)

                testReport = testReport[testReport['test report'].str.strip() != ''].reset_index(drop=True)

                testReport['test report'] = testReport['test report'].apply(lambda x: split_end(x, last_keyword_prefix))
                testReport = testReport.explode("test report").reset_index(drop=True)
                testReport['test report'] = testReport['test report'].apply(lambda x: split_start(x, first_keyword_prefix))
                testReport = testReport.explode("test report").reset_index(drop=True)
                testReport['test report'] = testReport['test report'].apply(lambda x: split_psb(x))
                testReport = testReport.explode("test report").reset_index(drop=True)

                # Apply final extraction and cleaning
                if len(testReport) > 0:
                    testReport[['type', 'test report']] = testReport['test report'].apply(extract_and_remove)
                    testReport['test report'] = testReport['test report'].str.strip()
                    testReport = testReport[~testReport['test report'].str.lower().isin(split_markers.keys())]
                    # append cert-report list 

                    testReport['test report'] = testReport['test report'].apply(lambda x: split_start(x, ['719']))
                    testReport = testReport.explode("test report").reset_index(drop=True)
                    testReport = testReport[testReport['test report'].str.strip() != 'Model'].reset_index(drop=True)
                    testReport = testReport[testReport['test report'].str.strip() != 'Model Type'].reset_index(drop=True)
                    testReport = testReport[testReport['test report'].str.strip() != ''].reset_index(drop=True)
                    testreport = testReport[testReport['test report'].str.strip() != '.'].reset_index(drop=True)
                    testreport = testReport[testReport['test report'].str.strip() != '('].reset_index(drop=True)
                    testreport = testReport[testReport['test report'].str.strip() != ')'].reset_index(drop=True)

                    reportCert.append(testReport)
                else:
                    reportMissingCount = reportMissingCount + 1
                

                extract.append({'Filename': pdf_path, 
                    'Certificate': coc, 
                    'Initial Certificate': initial_coc,
                    'History': history, 
                    'Initial Issue Date': issue_date, 
                    'Materials': materials,
                    'Integrity': integrity,
                    'Reports': "; ".join(set(testReport['test report'])),
                    #'all text': all_text,
                    #'concatenated reports': concatenated_reports
                })

                print(f"Processed {i}/{len(os.listdir(pdf_folder))}: {pdf_path}")
        
        except Exception as e:
            text = f"Error reading file: {e}"

        finally:
            gc.collect()

# Output certificate details
certExtract = pd.DataFrame(extract)

certExtract[['COC Number', 'Revision Number']] = certExtract['Certificate'].str.split('Rev.', n=1, expand=True)

# Extract counts
pdf_count = len([f for f in os.listdir(pdf_folder) if os.path.isfile(os.path.join(pdf_folder, f))])

# check processed files
if userOption == "all":
    print(f'PDFs to be processed: {len(base)}')
    print(f'Certificates downloaded: {pdf_count}')
    print(f'Certificates extracted: {len(certExtract)}')
    if pdf_count != len(base) != len(certExtract):
        print("Counts do not tally: run checkCertificateChanges.ipynb")
elif userOption == "new":
    print(f'PDFs to be processed: {len(add)}')
    print(f'New certificates extracted: {len(certExtract)}')
    if len(add) != len(certExtract):
        print("Counts do not tally: run checkCertificateChanges.ipynb")

# fill initial issue date with current issue date if not predecessor
merged = pd.merge(certExtract, base[['Certificate', 'Issue Date']], on='Certificate', how='left')
merged['True Initial Issue Date'] = np.where(
    (merged['History'] == "") & (merged['Initial Certificate'] != "-"),
    "",
    np.where(
        merged['Initial Issue Date'] != "",
        merged['Initial Issue Date'],
        merged['Issue Date'] 
    )
)

# Output hardware details
if len(hardwareReport) > 0:
    hardwareExtract = pd.concat(hardwareReport, ignore_index=True)
    hardwareExtract = hardwareExtract.drop_duplicates().reset_index(drop=True)
else:
   hardwareExtract = pd.DataFrame([]) 

print(f'Number of certificates with reports not extracted: {reportMissingCount}')

# Output report details
reportExtract = pd.concat(reportCert, ignore_index=True)
reportExtract = reportExtract.drop_duplicates().reset_index(drop=True)

if userOption == "all":
    excel_file = "Extracts.xlsx"
elif userOption == "new":
    excel_file = "New Extracts.xlsx"

with pd.ExcelWriter(excel_file, engine='openpyxl') as writer:
    merged.to_excel(writer, sheet_name='Certificate Extracts', index=False)
    hardwareExtract.to_excel(writer, sheet_name='Hardware Extracts', index=False)
    reportExtract.to_excel(writer, sheet_name='Report Extracts', index=False)

