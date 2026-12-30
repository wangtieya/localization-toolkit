import os
import re
from openpyxl import load_workbook
from openpyxl.styles import PatternFill


# Function to check and correct space around tags
def check_and_correct_tags(text):
    # Check and correct space around <NE> and <NE:name> tags
    # Ensure space before <NE> if not at the start of the text
    corrected_text = re.sub(r'(?<=\S)(<NE[^>]*>)', r' \1', text)  # Add space before <NE>
    # Ensure space after <NE> if not at the end of the text
    corrected_text = re.sub(r'(<NE[^>]*>)(?=\S)', r'\1 ', corrected_text)  # Add space after <NE>

    # Ensure space after </NE> if not at the end of the text
    corrected_text = re.sub(r'(?<=</NE>)(?=\S)', r' ', corrected_text)  # Ensure space after </NE>

    # Add space before </NE> if not at the start of the text
    corrected_text = re.sub(r'(?<=\S)(</NE>)', r' \1', corrected_text)  # Ensure space before </NE>

    # Repeat the same process for <NE:name> tags
    corrected_text = re.sub(r'(?<=\S)(<NE:name[^>]*>)', r' \1', corrected_text)  # Add space before <NE:name>
    corrected_text = re.sub(r'(<NE:name[^>]*>)(?=\S)', r'\1 ', corrected_text)  # Add space after <NE:name>
    corrected_text = re.sub(r'(?<=</NE:name>)(?=\S)', r' ', corrected_text)  # Add space after </NE:name>
    corrected_text = re.sub(r'(?<=\S)(</NE:name>)', r' \1', corrected_text)  # Add space before </NE:name>

    return corrected_text


# Function to extract tags from text
def extract_tags(text):
    # Find all the <NE> and <NE:name> tags in the text (only complete pairs)
    tags = re.findall(r'(<NE[^>]*>.*?</NE>)|(<NE:name[^>]*>.*?</NE:name>)', text)
    # Flatten the tuple and join the tags with new lines
    return "\n".join([tag[0] if tag[0] else tag[1] for tag in tags])


# Function to check for unpaired <NE> and <NE:name> tags
def check_unpaired_tags(text):
    # Check if there is an unpaired <NE> or <NE:name> tag (without the corresponding </NE> or </NE:name>)
    if text.count('<NE>') != text.count('</NE>') or text.count('<NE:name>') != text.count('</NE:name>'):
        return True
    return False


# Input file path
path = input("Enter the directory path to check Excel files: ")

# Scan the directory for Excel files
for file_name in os.listdir(path):
    if file_name.endswith(".xlsx"):
        file_path = os.path.join(path, file_name)
        print(f"Processing file: {file_name}")

        wb = load_workbook(file_path)
        sheet = wb.active

        # Get the max row to loop over
        max_row = sheet.max_row

        for row in range(2, max_row + 1):  # Start from row 2 to skip header
            d_cell = sheet.cell(row=row, column=4)  # Column D
            f_cell = sheet.cell(row=row, column=6)  # Column F

            d_text = d_cell.value
            f_text = f_cell.value

            # Check for unpaired tags in D and F columns
            unpaired_tag_d = check_unpaired_tags(d_text)
            unpaired_tag_f = check_unpaired_tags(f_text)

            # If unpaired tags are found, mark the entire cell red
            if unpaired_tag_d:
                red_fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
                d_cell.fill = red_fill

            if unpaired_tag_f:
                red_fill = PatternFill(start_color="FF0000", end_color="FF0000", fill_type="solid")
                f_cell.fill = red_fill

            # Check and correct tags in D and F columns
            corrected_d = check_and_correct_tags(d_text)
            corrected_f = check_and_correct_tags(f_text)

            # Update D and F columns with corrected text
            d_cell.value = corrected_d
            f_cell.value = corrected_f

            # Count tags in D and F columns
            d_tag_count = len(re.findall(r'<NE>', corrected_d)) + len(re.findall(r'<NE:name>', corrected_d))
            f_tag_count = len(re.findall(r'<NE>', corrected_f)) + len(re.findall(r'<NE:name>', corrected_f))

            # Highlight D and F cells yellow if tag counts don't match
            if d_tag_count != f_tag_count:
                yellow_fill = PatternFill(start_color="FFFF00", end_color="FFFF00", fill_type="solid")
                d_cell.fill = yellow_fill
                f_cell.fill = yellow_fill

            # Extract tags and place them into columns H and I (excluding unpaired tags)
            h_cell = sheet.cell(row=row, column=8)
            i_cell = sheet.cell(row=row, column=9)

            h_cell.value = extract_tags(d_text)
            i_cell.value = extract_tags(f_text)

        # Save the modified Excel file
        wb.save(file_path)

print("Processing completed.")