target_file = "rsqs_mapping_generator.py"
with open(target_file, "r", encoding="utf-8") as f:
    lines = f.readlines()

with open("scratch/final_data_dict.txt", "r", encoding="utf-8") as f:
    new_data = f.read()

start_idx = -1
end_idx = -1
for i, line in enumerate(lines):
    if line.startswith("DATA = {") or line.strip() == "DATA = {":
        start_idx = i
    if start_idx != -1 and line.strip() == "}" and i > start_idx:
        # Check next non-empty line
        next_line = ""
        for j in range(i+1, len(lines)):
            if lines[j].strip():
                next_line = lines[j]
                break
        if "#" in next_line or "def" in next_line or "@" in next_line:
            end_idx = i
            break

if start_idx != -1 and end_idx != -1:
    new_lines = lines[:start_idx] + ["DATA = " + new_data + "\n"] + lines[end_idx+1:]
    with open(target_file, "w", encoding="utf-8") as f:
        f.writelines(new_lines)
    print(f"Updated from {start_idx} to {end_idx}")
else:
    print(f"Failed analysis: start={start_idx}, end={end_idx}")
