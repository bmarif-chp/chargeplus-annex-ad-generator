import base64
import os
import textwrap

def encode_file(input_path, var_name):
    """Encodes a file as Base64 and stores it in a Python file."""
    with open(input_path, "rb") as f:
        encoded = base64.b64encode(f.read()).decode("utf-8")
    
    # Split long strings for readability
    wrapped_encoded = "\n".join(textwrap.wrap(encoded, width=80))
    
    return f"{var_name} = (\n    '''{wrapped_encoded}'''\n)\n\n"

# Collect embedded data
embedded_data = [
    "# Auto-generated file. Do not modify manually.\n",
    "import base64\n\n"
]

# Encode Excel file
if os.path.exists("data/data.xlsx"):
    embedded_data.append(encode_file("data/data.xlsx", "DATA_XLSX"))

# Encode all files in templates/
templates_folder = "templates"
for root, _, files in os.walk(templates_folder):
    for file in files:
        file_path = os.path.join(root, file)

        # Ensure valid variable names
        var_name = f"TEMPLATE_{file.replace('.', '_').replace('-', '_').replace(' ', '_').upper()}"

        embedded_data.append(encode_file(file_path, var_name))

logo_path = "templates/assets/logo.png"
if os.path.exists(logo_path):
    embedded_data.append(encode_file(logo_path, "LOGO_IMAGE"))

# Write to embedded_files.py in src/
with open("src/embedded_files.py", "w", encoding="utf-8") as f:
    f.writelines(embedded_data)

print("✅ Embedded files saved in embedded_files.py")
