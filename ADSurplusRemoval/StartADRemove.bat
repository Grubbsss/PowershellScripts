SET var=%cd%
powershell -Command "Start-Process -WindowStyle Maximized -Verb RunAs powershell '-NoExit -ExecutionPolicy Bypass -Command cd \\\"%var%\\\"; & \\\"./ADSurplusRemove.ps1\\\"' "