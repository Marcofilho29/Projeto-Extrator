import re

with open('planejamento_demissao.py', 'r', encoding='utf-8') as f:
    code = f.read()

# Replace ${'$' + '{something}'} with ${{something}}
# Also replacing `${'$' + '{something}'}`
# The original code looks like: ${'$' + '{cc}'}
new_code = re.sub(r'\$\{\'\$\'\s*\+\s*\'\{([^\}]+)\}\'\}', r'${{\1}}', code)

with open('planejamento_demissao.py', 'w', encoding='utf-8') as f:
    f.write(new_code)

print("Fixed tags!")
