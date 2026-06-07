target_file = "rsqs_mapping_generator.py"
with open(target_file, "r", encoding="utf-8") as f:
    content = f.read()

with open("scratch/final_data_mapped.txt", "r", encoding="utf-8") as f:
    new_data = f.read()

# Using regex to replace the DATA block
import re
new_content = re.sub(r'DATA = \{.*?\}\}', 'DATA = ' + new_data, content, flags=re.DOTALL)

with open(target_file, "w", encoding="utf-8") as f:
    f.write(new_content)

print("Updated rsqs_mapping_generator.py with regex.")
