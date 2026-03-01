from docx import Document
from docx.shared import Pt, RGBColor, Inches
from docx.enum.text import WD_ALIGN_PARAGRAPH
from docx.oxml.ns import qn
from docx.oxml import OxmlElement
import datetime

doc = Document()

# ── Title ──────────────────────────────────────────────────────────────────────
title = doc.add_heading('Sceptor Project – Code Documentation', level=0)
title.alignment = WD_ALIGN_PARAGRAPH.CENTER

doc.add_paragraph(
    f'Generated: {datetime.datetime.now().strftime("%Y-%m-%d %H:%M")}'
).alignment = WD_ALIGN_PARAGRAPH.CENTER

doc.add_paragraph('')

# ── 1. Project Overview ────────────────────────────────────────────────────────
doc.add_heading('1. Project Overview', level=1)
doc.add_paragraph(
    'The Sceptor project consists of two source files that together provide '
    'a lightweight web-server automation solution:\n'
    '\n'
    '  • sceptor.py  – A Python script that performs a simple arithmetic computation.\n'
    '  • sceptor.yml – An Ansible playbook that installs, configures, and starts '
    'an Nginx web server on target hosts.'
)

# ── 2. sceptor.py ─────────────────────────────────────────────────────────────
doc.add_heading('2. Python Script – sceptor.py', level=1)

doc.add_heading('2.1 Purpose', level=2)
doc.add_paragraph(
    'sceptor.py is a concise Python script whose sole statement evaluates the '
    'arithmetic expression 2 + 3 and prints the result (5) to standard output. '
    'It serves as the entry-point stub for the Sceptor project and can be '
    'expanded with additional logic as the project grows.'
)

doc.add_heading('2.2 Source Code', level=2)
code_para = doc.add_paragraph()
code_run = code_para.add_run('print(2+3)')
code_run.font.name = 'Courier New'
code_run.font.size = Pt(11)
code_run.font.color.rgb = RGBColor(0x1F, 0x49, 0x7D)

doc.add_heading('2.3 Code Breakdown', level=2)
table = doc.add_table(rows=1, cols=3)
table.style = 'Light List Accent 1'
hdr = table.rows[0].cells
hdr[0].text = 'Element'
hdr[1].text = 'Value'
hdr[2].text = 'Description'
for cell in hdr:
    for para in cell.paragraphs:
        for run in para.runs:
            run.bold = True

rows = [
    ('Built-in function', 'print()', 'Writes its argument to stdout followed by a newline.'),
    ('Expression',        '2 + 3',   'Integer addition; evaluates to the integer 5.'),
    ('Output',           '5',        'The value printed when the script is executed.'),
    ('Language',         'Python 3', 'Compatible with any Python 3.x interpreter.'),
]
for elem, val, desc in rows:
    r = table.add_row().cells
    r[0].text = elem
    r[1].text = val
    r[2].text = desc

doc.add_heading('2.4 Execution', level=2)
doc.add_paragraph(
    'Run the script from a terminal with:\n'
)
exec_para = doc.add_paragraph()
exec_run = exec_para.add_run('python sceptor.py')
exec_run.font.name = 'Courier New'
exec_run.font.size = Pt(11)
exec_run.font.color.rgb = RGBColor(0x1F, 0x49, 0x7D)
doc.add_paragraph('Expected output:')
out_para = doc.add_paragraph()
out_run = out_para.add_run('5')
out_run.font.name = 'Courier New'
out_run.font.size = Pt(11)
out_run.font.color.rgb = RGBColor(0x1F, 0x49, 0x7D)

doc.add_heading('2.5 Analysis Summary', level=2)
doc.add_paragraph(
    '• Functions defined : 0\n'
    '• Classes defined   : 0\n'
    '• Imports           : 0\n'
    '• Global variables  : 0\n'
    '• Lines of code     : 1'
)

# ── 3. sceptor.yml ────────────────────────────────────────────────────────────
doc.add_heading('3. Ansible Playbook – sceptor.yml', level=1)

doc.add_heading('3.1 Purpose', level=2)
doc.add_paragraph(
    'sceptor.yml is an Ansible playbook that automates the full lifecycle of an '
    'Nginx web server: installation, custom content deployment, and service '
    'management. It targets all hosts defined in the active Ansible inventory '
    'and requires privilege escalation (become: yes) to perform system-level '
    'operations.'
)

doc.add_heading('3.2 Source Code', level=2)
yaml_code = """\
- name: Setup and configure web server
  hosts: all
  become: yes
  tasks:
    - name: Ensure nginx is installed
      ansible.builtin.package:
        name: nginx
        state: present

    - name: Copy custom index.html
      ansible.builtin.copy:
        content: "<h1>Managed by Ansible</h1>"
        dest: /var/www/html/index.html
        mode: '0644'

    - name: Ensure nginx is started and enabled
      ansible.builtin.service:
        name: nginx
        state: started
        enabled: yes"""
code_para2 = doc.add_paragraph()
code_run2 = code_para2.add_run(yaml_code)
code_run2.font.name = 'Courier New'
code_run2.font.size = Pt(9)
code_run2.font.color.rgb = RGBColor(0x1F, 0x49, 0x7D)

doc.add_heading('3.3 Playbook Metadata', level=2)
meta_table = doc.add_table(rows=1, cols=2)
meta_table.style = 'Light List Accent 1'
mh = meta_table.rows[0].cells
mh[0].text = 'Attribute'
mh[1].text = 'Value'
for cell in mh:
    for para in cell.paragraphs:
        for run in para.runs:
            run.bold = True

meta_rows = [
    ('Play Name',          'Setup and configure web server'),
    ('Target Hosts',       'all'),
    ('Privilege Escalation', 'Yes (become: yes)'),
    ('Number of Tasks',    '3'),
    ('Number of Roles',    '0'),
    ('Number of Handlers', '0'),
    ('Variables Defined',  '0'),
]
for attr, val in meta_rows:
    r = meta_table.add_row().cells
    r[0].text = attr
    r[1].text = val

doc.add_heading('3.4 Task Reference', level=2)

# Task 1
doc.add_heading('Task 1 – Ensure nginx is installed', level=3)
t1 = doc.add_table(rows=1, cols=2)
t1.style = 'Light List Accent 1'
t1h = t1.rows[0].cells
t1h[0].text = 'Parameter'
t1h[1].text = 'Value'
for cell in t1h:
    for para in cell.paragraphs:
        for run in para.runs:
            run.bold = True
for param, val in [('Module', 'ansible.builtin.package'),
                   ('name',   'nginx'),
                   ('state',  'present')]:
    r = t1.add_row().cells
    r[0].text = param
    r[1].text = val
doc.add_paragraph(
    'Description: Uses the cross-platform package module to install Nginx. '
    'Setting state to "present" ensures the package is installed but does not '
    'upgrade it if already present.'
)

# Task 2
doc.add_heading('Task 2 – Copy custom index.html', level=3)
t2 = doc.add_table(rows=1, cols=2)
t2.style = 'Light List Accent 1'
t2h = t2.rows[0].cells
t2h[0].text = 'Parameter'
t2h[1].text = 'Value'
for cell in t2h:
    for para in cell.paragraphs:
        for run in para.runs:
            run.bold = True
for param, val in [('Module',  'ansible.builtin.copy'),
                   ('content', '<h1>Managed by Ansible</h1>'),
                   ('dest',    '/var/www/html/index.html'),
                   ('mode',    '0644')]:
    r = t2.add_row().cells
    r[0].text = param
    r[1].text = val
doc.add_paragraph(
    'Description: Writes an inline HTML string directly to the Nginx document root '
    'as index.html. File permissions are set to 0644 (owner read/write, '
    'group and others read-only).'
)

# Task 3
doc.add_heading('Task 3 – Ensure nginx is started and enabled', level=3)
t3 = doc.add_table(rows=1, cols=2)
t3.style = 'Light List Accent 1'
t3h = t3.rows[0].cells
t3h[0].text = 'Parameter'
t3h[1].text = 'Value'
for cell in t3h:
    for para in cell.paragraphs:
        for run in para.runs:
            run.bold = True
for param, val in [('Module',  'ansible.builtin.service'),
                   ('name',    'nginx'),
                   ('state',   'started'),
                   ('enabled', 'yes')]:
    r = t3.add_row().cells
    r[0].text = param
    r[1].text = val
doc.add_paragraph(
    'Description: Starts the Nginx service immediately and configures it to '
    'launch automatically on system boot (enabled: yes). Idempotent – if the '
    'service is already running, no change is made.'
)

doc.add_heading('3.5 Execution', level=2)
doc.add_paragraph('Run the playbook against your inventory with:')
exec2 = doc.add_paragraph()
er2 = exec2.add_run('ansible-playbook -i <inventory> sceptor.yml')
er2.font.name = 'Courier New'
er2.font.size = Pt(11)
er2.font.color.rgb = RGBColor(0x1F, 0x49, 0x7D)
doc.add_paragraph(
    'Flags of interest:\n'
    '  --check      Dry-run mode; no changes are applied.\n'
    '  --diff       Show file diffs for copy/template tasks.\n'
    '  -v / -vvv    Increase verbosity for debugging.'
)

# ── 4. Idempotency ────────────────────────────────────────────────────────────
doc.add_heading('4. Idempotency & Safety', level=1)
doc.add_paragraph(
    'All three Ansible tasks are idempotent by design:\n\n'
    '  • ansible.builtin.package checks whether Nginx is already installed '
    'before attempting installation.\n'
    '  • ansible.builtin.copy computes a checksum of the destination file and '
    'only writes if the content differs.\n'
    '  • ansible.builtin.service reads the current service state and skips '
    'start/enable operations if already satisfied.\n\n'
    'This means the playbook can be re-run safely at any time without causing '
    'unintended side effects.'
)

# ── 5. Requirements ───────────────────────────────────────────────────────────
doc.add_heading('5. Requirements & Dependencies', level=1)
req_table = doc.add_table(rows=1, cols=3)
req_table.style = 'Light List Accent 1'
rh = req_table.rows[0].cells
rh[0].text = 'Component'
rh[1].text = 'Minimum Version'
rh[2].text = 'Notes'
for cell in rh:
    for para in cell.paragraphs:
        for run in para.runs:
            run.bold = True
req_rows = [
    ('Python',          '3.6+',   'Required to run sceptor.py'),
    ('Ansible',         '2.9+',   'Required to run sceptor.yml'),
    ('Target OS',       'Linux',  'Nginx package available via system package manager'),
    ('SSH Access',      'Required', 'Ansible connects to managed hosts over SSH'),
    ('Privilege (sudo)','Required', 'become: yes requires sudo rights on managed hosts'),
]
for comp, ver, note in req_rows:
    r = req_table.add_row().cells
    r[0].text = comp
    r[1].text = ver
    r[2].text = note

# ── 6. File Summary ───────────────────────────────────────────────────────────
doc.add_heading('6. File Summary', level=1)
sum_table = doc.add_table(rows=1, cols=4)
sum_table.style = 'Light List Accent 1'
sh = sum_table.rows[0].cells
sh[0].text = 'File'
sh[1].text = 'Type'
sh[2].text = 'Lines'
sh[3].text = 'Key Action'
for cell in sh:
    for para in cell.paragraphs:
        for run in para.runs:
            run.bold = True
for f, t, l, k in [('sceptor.py',  'Python',          '1',  'Print result of 2+3'),
                    ('sceptor.yml', 'Ansible Playbook', '21', 'Install & configure Nginx')]:
    r = sum_table.add_row().cells
    r[0].text = f
    r[1].text = t
    r[2].text = l
    r[3].text = k

# ── Save ──────────────────────────────────────────────────────────────────────
doc.save('sceptor_documentation.docx')
print('Document saved: sceptor_documentation.docx')
