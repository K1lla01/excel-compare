' Запустить программу.vbs
'
' Этот файл запускает программу БЕЗ появления чёрного окна консоли.
' Именно на него будет ссылаться ярлык на Рабочем столе / в меню Пуск.
'
' Ничего в этом файле менять не нужно — он рассчитан на то, что рядом,
' в этой же папке, лежат: подпапка "python" (портативный Python) и
' файл run_app.py.

Set objShell = CreateObject("WScript.Shell")
Set objFSO = CreateObject("Scripting.FileSystemObject")

' Папка, где лежит сам этот .vbs файл
strFolder = objFSO.GetParentFolderName(WScript.ScriptFullName)

pythonExe = strFolder & "\python\python.exe"
scriptFile = strFolder & "\run_app.py"

objShell.CurrentDirectory = strFolder

' Запуск: 0 = окно скрыто, False = не ждать завершения (программа работает,
' пока открыт браузер / пока не завершена через Диспетчер задач)
objShell.Run """" & pythonExe & """ """ & scriptFile & """", 0, False
