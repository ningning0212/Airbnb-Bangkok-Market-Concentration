import os, sys, nbformat
from pathlib import Path
from IPython.terminal.interactiveshell import TerminalInteractiveShell as InteractiveShell
from IPython.utils.capture import capture_output
p=Path('Airbnb_Bangkok_Team3_Analysis.ipynb').resolve()
n=nbformat.read(p,as_version=4);os.chdir(p.parent)
shell=InteractiveShell.instance();shell.run_line_magic('matplotlib','inline')
shell.display_formatter.active_types=['text/plain','text/html','image/png','image/svg+xml','text/markdown','application/json']
for i,cell in enumerate(n.cells):
 if cell.cell_type!='code':continue
 print('Running cell',i+1,flush=True)
 with capture_output(stdout=True,stderr=True,display=True) as cap:
  result=shell.run_cell(cell.source,store_history=True)
 cell.execution_count=shell.execution_count-1
 cell.outputs=[]
 if cap.stdout:cell.outputs.append(nbformat.v4.new_output('stream',name='stdout',text=cap.stdout))
 if cap.stderr:cell.outputs.append(nbformat.v4.new_output('stream',name='stderr',text=cap.stderr))
 for o in cap.outputs:cell.outputs.append(nbformat.v4.new_output('display_data',data=o.data,metadata=o.metadata))
 nbformat.write(n,p)
 if result.error_before_exec or result.error_in_exec:
  print(cap.stdout,cap.stderr);raise RuntimeError(str(result.error_before_exec or result.error_in_exec))
print('All cells executed in a fresh IPython process; rich outputs saved.')
