import subprocess
import re

res_a = subprocess.run(['git', 'help', '-a'], capture_output=True, text=True, encoding='utf-8')
all_names = set(re.findall(r'\b[a-z0-9-]{2,}\b', res_a.stdout))
res_all = subprocess.run(['git', 'help', '--all'], capture_output=True, text=True, encoding='utf-8')
official = re.findall(r'^\s\s\s?([a-z0-9-]+)', res_all.stdout, re.MULTILINE)

# Список тех, по кому у нас нет инфы
unknown = sorted([n for n in all_names if n not in official and not n.startswith('git')])
print("\n".join(unknown))
