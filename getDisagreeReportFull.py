import pandas as pd
import os
from datetime import datetime
from openpyxl.styles import Alignment
from utils import autofit_excel_dimensions, get_dev_lead_name, get_last_working_day, copy_file_from_network


def get_disagree_stats_by_id(excel_path, input_process_type, date_str):
    df = pd.read_excel(excel_path)

    #Create a clean version of JsonComments for filtering
    no_action_needed = ['no tech action needed', 'tech action not needed', 'tech not action needed', 'action not needed', 'no tech needed']    #Ensure these are in lower case
    starts_with = ['valid no match', 'valid nomatch', 'valid no-match']
    df['JsonComments_clean'] = df['JsonComments'].astype(str).str.replace('  ', ' ', regex=False).str.lower()

    # Filter for ProcessType, DisAgree, and JsonComments not containing any no_action_needed value
    filtered = df[
        (df['ProcessType'] == input_process_type) &
        (df['DisAgree'] == 'Disagree') &
        (~df['JsonComments_clean'].apply(lambda x: any(n in x for n in no_action_needed))) &
        (~df['JsonComments_clean'].apply(lambda x: any(x.startswith(s) for s in starts_with)))
    ]
    unique_ids = filtered['Id'].unique()

    results = []

    for current_id in unique_ids:
        id_process_filtered = df[(df['Id'] == current_id) & (df['ProcessType'] == input_process_type)]

        # Step 1: Count total rows
        total_rows = len(id_process_filtered)

        # Step 2: Filter on "DisAgree" == "Disagree" and "tech action not needed" , then count
        disagree_rows = id_process_filtered[
            (id_process_filtered['DisAgree'] == 'Disagree') &
            (~id_process_filtered['JsonComments_clean'].apply(lambda x: any(n in x for n in no_action_needed))) &
            (~id_process_filtered['JsonComments_clean'].apply(lambda x: any(x.startswith(s) for s in starts_with)))
        ]

        disagree_count = len(disagree_rows)

        # Step 3: Get "SNO" column as sorted list
        disagree_snos = sorted(disagree_rows['SNO'].tolist())

        # Step 4: Get subsystem and compare name, then Append result as a dictionary
        subsystem, comparator_name = [part.strip() for part in input_process_type.split("-", 1)]

        # Step 5: Get dev_lead for comparator_name ---
        dev_lead = get_dev_lead_name(comparator_name)      

        # Step 6: Get results in the specified format
        # Format date_str to dd-MMM-yyyy
        quic_exec_date = datetime.strptime(date_str, "%m%d%Y").strftime("%d-%b-%Y")
        results.append({
            "QUIC Version": "QUIC P2",
            "Subsystem name": subsystem,
            "Comparator Name" : comparator_name,
            "Request Id": current_id,
            "Scheduled Go-Live Date": "1-Jun-2025",
            "QUIC Execution Date": quic_exec_date,
            "No. Of Disagrees": disagree_count,
            "Total Rows": total_rows,
            "Assigned to": dev_lead,
            "Status" : "Work In Progress",
            "Comments": "Disagree SNO - " + ", ".join(map(str, disagree_snos)),  # Prefix string
            "Open/ Closed" : "Open"
        })

    return results

#Step 1: Copy the QUIC Data file for LWD to current workspace from NFS
workspace_dir = os.getcwd()  # Get current working directory
compare_file = "QUIC P2 - Test & Learn - Compare Book.xlsx"
if not os.path.exists(compare_file):
    raise FileNotFoundError(f"The file {compare_file} does not exist.")
last_working_day = get_last_working_day(ref_date="08-08-2025")
quic_file_name = f"QUIC_Data_{last_working_day}.xlsx"
network_file = r"\\wdcnapss515.internal.cigna.com\OIA_HYPERAUTOMATIONCIGNAIDPPROD_SBC\Quality_Compare_ClientAI\RCA\Daily_Data_Sheet"
quic_file_path = os.path.join(network_file, quic_file_name)
print(f"Copying file from NFS to CWD: {quic_file_name}")
copy_file_from_network(quic_file_path)

# Step 2: Creating the Disgaree Intermediate Report for all Process Types
print(f"Creating Full Intermediate Disagree Report: {quic_file_name}")
df = pd.read_excel(quic_file_name)

# Step 2.1: Get all unique process types
process_types = df['ProcessType'].dropna().unique()

results = []

# Step 2.1: For each process type, get unique Ids where DisAgree == 'Disagree'
for process_type in process_types:
    filtered = df[(df['ProcessType'] == process_type) & (df['DisAgree'] == 'Disagree')]
    unique_ids = filtered['Id'].dropna().unique()
    for req_id in unique_ids:
        results.append({
            "Process Type": process_type,
            "Request ID": req_id
        })

# Step 2.2: Create a DataFrame and save to Excel
result_df = pd.DataFrame(results)
output_report_name = f"01_GetDisagreeReq_{last_working_day}.xlsx"
output_path = os.path.join(workspace_dir, output_report_name)
result_df.to_excel(output_path, index=False)

wb, ws = autofit_excel_dimensions(output_path)
wb.save(output_path)

# Step 3.1: Read the Disagree Request Report, for all Process Types
print(f"Creating Today's RCA Task Report for : {quic_file_name}")
disagreeRCA_report_name = f"01_GetDisagreeReq_{last_working_day}.xlsx"
disagree_df = pd.read_excel(disagreeRCA_report_name)

# Step 3.2: Get unique list for Process Type
process_type_list = disagree_df['Process Type'].dropna().astype(str).str.strip().unique().tolist()
#print("Process Types:", process_type_list)

# Step 4.1: Read the Test & Learn - Compare report" to get in-scope comparator names
compare_in_scope_df = pd.read_excel(compare_file, sheet_name="P2 Compare")

# Step 4.2: Get unique list for in-scope Process Type
comparator_names_in_scope = compare_in_scope_df['Comparator Name'].dropna().astype(str).str.strip().unique().tolist()

# Step 5: Filter process_type_list to keep only those present in comparator_names_in_scope
filtered_process_type_list = [
    pt for pt in process_type_list
    if pt.split("-", 1)[-1].strip() in comparator_names_in_scope
]
print("Filtered Process Types:", filtered_process_type_list)

# Step 6: Collect results for each process type
final_results = []
for process_type in filtered_process_type_list:
    results = get_disagree_stats_by_id(quic_file_name, process_type, last_working_day)
    if results:
        final_results.extend(results)

# Sort results by "Subsystem name"
final_results = sorted(final_results, key=lambda x: x["Subsystem name"])

# Step 6: Dump results to a final report
results_df = pd.DataFrame(final_results)
output_report_name = f"QUIC P2 - Test & Learn - DisgAree RCAs_{last_working_day}.xlsx"
output_path = os.path.join(workspace_dir, output_report_name)
results_df.to_excel(output_path, index=False)
print(f"Created today's RCA Report : {output_report_name}")

# Step 7: Autofit dimensions and apply formatting
wb, ws = autofit_excel_dimensions(output_path)
# Center align columns E to H and J
center_alignment = Alignment(horizontal='center', vertical='center')
for col_letter in ['E', 'F', 'G', 'H', 'J']:
    for cell in ws[col_letter]:
        cell.alignment = center_alignment

# Wrap text for column K (Comments)
wrap_alignment = Alignment(wrap_text=True)
for cell in ws['K']:
    cell.alignment = wrap_alignment
wb.save(output_path)

print(f"Today's RCA Report saved at : {output_path}")