Set UAC = CreateObject("Shell.Application")
UAC.ShellExecute "poetry", "run python src/autocad_tasks/main.py", "D:\Pycharm Projects\AutoCAD\RunPlot", "runas", 1
