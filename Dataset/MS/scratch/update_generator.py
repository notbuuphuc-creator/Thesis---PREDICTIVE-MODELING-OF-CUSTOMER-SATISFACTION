import os

with open("scratch/data_dict.txt", "r", encoding="utf-8") as f:
    new_data_content = f.read()

target_file = "rsqs_mapping_generator.py"
with open(target_file, "r", encoding="utf-8") as f:
    lines = f.readlines()

start_line = -1
end_line = -1

for i, line in enumerate(lines):
    if line.strip().startswith("DATA = {"):
        start_line = i
    if start_line != -1 and line.strip() == "}":
        # Check if the previous line is part of DATA or if it's the end of the top-level dict
        # In the file, the last line of DATA is line 273 (})
        # Let's be more precise
        pass

# The DATA dictionary starts at line 70 and ends at line 273
# Let's find index of line 70 and 273 (0-indexed)
# Start: "DATA = {"
# End: "}" followed by empty lines or next section

start_idx = -1
end_idx = -1
for i, line in enumerate(lines):
    if "DATA = {" in line:
        start_idx = i
    if start_idx != -1 and line.strip() == "}" and i > start_idx + 50: # Avoid inner braces
        # Confirm it's the right brace
        if i + 1 < len(lines) and ("# =" in lines[i+2] or "def " in lines[i+1]):
             end_idx = i
             break

if start_idx != -1 and end_idx != -1:
    new_lines = lines[:start_idx] + ["DATA = " + new_data_content + "\n"] + lines[end_idx+1:]
    with open(target_file, "w", encoding="utf-8") as f:
        f.writelines(new_lines)
    print(f"Successfully updated {target_file}")
else:
    print(f"Could not find DATA boundaries: start={start_idx}, end={end_idx}")
