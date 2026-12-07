' ThreadsAutoPoster - Muse Multi-Pane Monitor Zero-CMD Launcher (100% ASCII-Safe)
Option Explicit
Dim WshShell, fso, currentDir, subDir, scriptPath, corePath, batPath, isTemp
Dim bestPyExe, bestPyArgs, fallbackPyExe, fallbackPyArgs
Dim launchExe, launchArgs, launchCmd, pyDir

Function JText(s)
    Dim res, parts, i, val
    parts = Split(s, ",")
    res = ""
    For i = 0 To UBound(parts)
        val = Trim(parts(i))
        If val <> "" Then res = res & ChrW(CLng(val))
    Next
    JText = res
End Function

Function NormalizeDir(d)
    If d = "" Then
        NormalizeDir = ""
        Exit Function
    End If
    If Right(d, 1) <> "\" Then
        NormalizeDir = d & "\"
    Else
        NormalizeDir = d
    End If
End Function

Function RunHiddenCheck(exePath, args, pyCode)
    RunHiddenCheck = False
    If exePath = "" Then Exit Function
    If InStr(1, exePath, "WindowsApps", 1) > 0 Then Exit Function
    If InStr(exePath, "\") > 0 Then
        If Not fso.FileExists(exePath) Then Exit Function
    End If
    On Error Resume Next
    Dim ret, cmd
    If args <> "" Then
        cmd = """" & exePath & """ " & args & " -c """ & pyCode & """"
    Else
        cmd = """" & exePath & """ -c """ & pyCode & """"
    End If
    ret = WshShell.Run(cmd, 0, True)
    If Err.Number = 0 And ret = 0 Then
        RunHiddenCheck = True
    End If
    On Error GoTo 0
End Function

Sub EvaluateCandidate(exePath, args)
    If bestPyExe <> "" Then Exit Sub
    If exePath = "" Then Exit Sub
    If InStr(1, exePath, "WindowsApps", 1) > 0 Then Exit Sub
    If InStr(exePath, "\") > 0 Then
        If Not fso.FileExists(exePath) Then Exit Sub
    End If

    If Not RunHiddenCheck(exePath, args, "import sys") Then Exit Sub

    If fallbackPyExe = "" Then
        fallbackPyExe = exePath
        fallbackPyArgs = args
    End If

    ' Pass 1 priority: Python that ALREADY has PySide6 + QtWebEngineWidgets + openpyxl installed
    If RunHiddenCheck(exePath, args, "import PySide6, PySide6.QtWebEngineWidgets, openpyxl") Then
        bestPyExe = exePath
        bestPyArgs = args
    End If
End Sub

Sub ScanAllPythons()
    bestPyExe = ""
    bestPyArgs = ""
    fallbackPyExe = ""
    fallbackPyArgs = ""

    ' 1. PATH python.exe / py.exe -3 first
    EvaluateCandidate "python.exe", ""
    If bestPyExe <> "" Then Exit Sub
    EvaluateCandidate "py.exe", "-3"
    If bestPyExe <> "" Then Exit Sub

    ' 2. Windows Registry (HKCU then HKLM, normalizing trailing backslash)
    Dim regRoots, ver, root, base
    regRoots = Array("HKCU\Software\Python\PythonCore\", "HKLM\Software\Python\PythonCore\")
    For Each root In regRoots
        For Each ver In Array("3.12", "3.11", "3.13", "3.10", "3.9")
            On Error Resume Next
            base = WshShell.RegRead(root & ver & "\InstallPath\")
            If Err.Number = 0 And base <> "" Then
                base = NormalizeDir(base)
                On Error GoTo 0
                EvaluateCandidate base & "python.exe", ""
                If bestPyExe <> "" Then Exit Sub
            Else
                On Error GoTo 0
            End If
        Next
    Next

    ' 3. Standard installation folders
    Dim cand, candidates, localApp, progFiles
    localApp = WshShell.ExpandEnvironmentStrings("%LOCALAPPDATA%")
    progFiles = WshShell.ExpandEnvironmentStrings("%ProgramFiles%")
    candidates = Array(_
        localApp & "\Programs\Python\Python312\python.exe", _
        localApp & "\Programs\Python\Python311\python.exe", _
        localApp & "\Programs\Python\Python313\python.exe", _
        localApp & "\Programs\Python\Python310\python.exe", _
        progFiles & "\Python312\python.exe", _
        progFiles & "\Python311\python.exe", _
        progFiles & "\Python313\python.exe", _
        progFiles & "\Python310\python.exe", _
        "C:\Python312\python.exe", _
        "C:\Python311\python.exe", _
        "C:\Python313\python.exe" _
    )
    For Each cand In candidates
        EvaluateCandidate cand, ""
        If bestPyExe <> "" Then Exit Sub
    Next
End Sub

Set WshShell = CreateObject("WScript.Shell")
Set fso = CreateObject("Scripting.FileSystemObject")
currentDir = fso.GetParentFolderName(WScript.ScriptFullName)

isTemp = False
If InStr(1, currentDir, "\Temp", 1) > 0 Or InStr(1, currentDir, "Temp1_", 1) > 0 Then
    isTemp = True
End If

scriptPath = currentDir & "\muse_monitor_app.py"
corePath = currentDir & "\muse_core\isolated_pane_worker.py"
batPath = currentDir & "\start_muse_monitor.bat"

' Support subfolder layout (e.g. ThreadsAutoPoster\muse_monitor_app.py)
If Not fso.FileExists(scriptPath) Or Not fso.FileExists(corePath) Then
    subDir = currentDir & "\ThreadsAutoPoster"
    If fso.FileExists(subDir & "\muse_monitor_app.py") And fso.FileExists(subDir & "\muse_core\isolated_pane_worker.py") Then
        currentDir = subDir
        scriptPath = currentDir & "\muse_monitor_app.py"
        corePath = currentDir & "\muse_core\isolated_pane_worker.py"
        batPath = currentDir & "\start_muse_monitor.bat"
    Else
        If isTemp Then
            MsgBox "Please extract the entire ZIP folder first, then run start_muse_monitor.vbs from the extracted folder.", 48, "Muse Monitor"
        Else
            MsgBox "muse_monitor_app.py or muse_core\isolated_pane_worker.py was not found in this folder.", 16, "Muse Monitor"
        End If
        WScript.Quit 1
    End If
End If

WshShell.CurrentDirectory = currentDir
WshShell.Environment("Process")("QTWEBENGINE_DISABLE_SANDBOX") = "1"
WshShell.Environment("Process")("PYTHONUTF8") = "1"

ScanAllPythons

If bestPyExe = "" Then
    If fallbackPyExe = "" Then
        Dim setupBat
        setupBat = currentDir & "\0_Python" & JText("29872,22659,12475,12483,12488,12450,12483,12503") & ".bat"
        If fso.FileExists(setupBat) Then
            WshShell.Run """" & setupBat & """", 1, False
        ElseIf fso.FileExists(batPath) Then
            WshShell.Run """" & batPath & """", 1, False
        Else
            MsgBox "Python 3 (3.10 - 3.13) was not found. Please run 0_Python setup or install Python 3 first.", 16, "Muse Monitor"
        End If
        WScript.Quit 1
    End If

    ' Python exists, but PySide6/openpyxl is not installed yet -> run start_muse_monitor.bat visibly to auto-install
    If fso.FileExists(batPath) Then
        WshShell.Run """" & batPath & """", 1, False
    Else
        MsgBox "PySide6 or openpyxl is not installed. Please run start_muse_monitor.bat once to install required packages.", 48, "Muse Monitor"
    End If
    WScript.Quit 0
End If

' Resolve sibling pythonw.exe / pyw.exe from the verified bestPyExe so no console window flashes
launchExe = bestPyExe
launchArgs = bestPyArgs

If LCase(launchExe) = "py.exe" Then
    If RunHiddenCheck("pyw.exe", "-3", "import sys") Then
        launchExe = "pyw.exe"
        launchArgs = "-3"
    End If
ElseIf LCase(launchExe) = "python.exe" Then
    If RunHiddenCheck("pythonw.exe", "", "import sys") Then
        launchExe = "pythonw.exe"
        launchArgs = ""
    End If
Else
    pyDir = fso.GetParentFolderName(launchExe)
    If pyDir <> "" And fso.FileExists(pyDir & "\pythonw.exe") Then
        launchExe = pyDir & "\pythonw.exe"
        launchArgs = ""
    End If
End If

If launchArgs <> "" Then
    launchCmd = """" & launchExe & """ " & launchArgs & " """ & scriptPath & """"
Else
    launchCmd = """" & launchExe & """ """ & scriptPath & """"
End If

On Error Resume Next
WshShell.Run launchCmd, 0, False
If Err.Number <> 0 Then
    Dim errMsg
    errMsg = Err.Description
    Err.Clear
    On Error GoTo 0
    If fso.FileExists(batPath) Then
        WshShell.Run """" & batPath & """", 1, False
    Else
        MsgBox "Muse Monitor failed to launch: " & errMsg & vbCrLf & "Please try running start_muse_monitor.bat.", 16, "Muse Monitor"
    End If
End If
On Error GoTo 0
