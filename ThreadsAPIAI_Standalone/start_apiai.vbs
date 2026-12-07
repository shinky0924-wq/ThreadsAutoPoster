Option Explicit

Dim fso, sh, curDir, scriptPath, pywExe, cmd, errNum

Set fso = CreateObject("Scripting.FileSystemObject")
Set sh = CreateObject("WScript.Shell")

Function JText(codes)
    Dim arr, i, s
    arr = Split(codes, ",")
    s = ""
    For i = 0 To UBound(arr)
        If Trim(arr(i)) <> "" Then
            s = s & ChrW(CLng(Trim(arr(i))))
        End If
    Next
    JText = s
End Function

Function NormDir(p)
    Dim s
    s = Trim(p)
    Do While Right(s, 1) = "\"
        s = Left(s, Len(s) - 1)
    Loop
    NormDir = s
End Function

Function HasDeps(pyExe)
    Dim rc
    HasDeps = False
    If pyExe = "" Then Exit Function
    On Error Resume Next
    rc = sh.Run("""" & pyExe & """ -c ""import openpyxl, tkinter""", 0, True)
    If Err.Number = 0 And rc = 0 Then HasDeps = True
    Err.Clear
    On Error GoTo 0
End Function

Function ToPyw(pyExe)
    Dim p
    p = pyExe
    If LCase(Right(p, 10)) = "python.exe" Then
        Dim cand
        cand = Left(p, Len(p) - 10) & "pythonw.exe"
        If fso.FileExists(cand) Then
            ToPyw = cand
            Exit Function
        End If
    End If
    ToPyw = p
End Function

Function FindPython(requireDeps)
    Dim cands, i, localApp, regKeys, rk, val, exePath
    FindPython = ""
    localApp = sh.ExpandEnvironmentStrings("%LOCALAPPDATA%")

    cands = Array( _
        localApp & "\Programs\Python\Python313\python.exe", _
        localApp & "\Programs\Python\Python312\python.exe", _
        localApp & "\Programs\Python\Python311\python.exe", _
        localApp & "\Programs\Python\Python310\python.exe", _
        "C:\Python313\python.exe", _
        "C:\Python312\python.exe", _
        "C:\Python311\python.exe" _
    )

    For i = 0 To UBound(cands)
        If fso.FileExists(cands(i)) Then
            If (Not requireDeps) Or HasDeps(cands(i)) Then
                FindPython = cands(i)
                Exit Function
            End If
        End If
    Next

    regKeys = Array( _
        "HKCU\SOFTWARE\Python\PythonCore\3.13\InstallPath\", _
        "HKCU\SOFTWARE\Python\PythonCore\3.12\InstallPath\", _
        "HKCU\SOFTWARE\Python\PythonCore\3.11\InstallPath\", _
        "HKCU\SOFTWARE\Python\PythonCore\3.10\InstallPath\", _
        "HKLM\SOFTWARE\Python\PythonCore\3.13\InstallPath\", _
        "HKLM\SOFTWARE\Python\PythonCore\3.12\InstallPath\", _
        "HKLM\SOFTWARE\Python\PythonCore\3.11\InstallPath\" _
    )
    For Each rk In regKeys
        On Error Resume Next
        val = sh.RegRead(rk)
        If Err.Number = 0 And Trim(val) <> "" Then
            exePath = NormDir(val) & "\python.exe"
            If fso.FileExists(exePath) Then
                If (Not requireDeps) Or HasDeps(exePath) Then
                    FindPython = exePath
                    On Error GoTo 0
                    Exit Function
                End If
            End If
        End If
        Err.Clear
        On Error GoTo 0
    Next

    ' Fallback via py launcher on PATH
    On Error Resume Next
    If requireDeps Then
        If sh.Run("py -3 -c ""import openpyxl, tkinter""", 0, True) = 0 Then
            FindPython = "pyw -3"
            On Error GoTo 0
            Exit Function
        End If
    Else
        If sh.Run("py -3 -V", 0, True) = 0 Then
            FindPython = "pyw -3"
            On Error GoTo 0
            Exit Function
        End If
    End If
    Err.Clear
    On Error GoTo 0
End Function

curDir = fso.GetParentFolderName(WScript.ScriptFullName)
scriptPath = curDir & "\threads_apiai_app.py"
If Not fso.FileExists(scriptPath) Then
    If fso.FileExists(curDir & "\ThreadsAPIAI\threads_apiai_app.py") Then
        curDir = curDir & "\ThreadsAPIAI"
        scriptPath = curDir & "\threads_apiai_app.py"
    End If
End If

If Not fso.FileExists(scriptPath) Then
    MsgBox "threads_apiai_app.py was not found in: " & curDir, 16, "Threads APIAI"
    WScript.Quit 1
End If

Dim pyExe
pyExe = FindPython(True)
If pyExe = "" Then pyExe = FindPython(False)

sh.CurrentDirectory = curDir

If pyExe = "" Then
    If fso.FileExists(curDir & "\start_apiai.bat") Then
        sh.Run """" & curDir & "\start_apiai.bat""", 1, False
    Else
        MsgBox "Python not found. Please run 0_" & JText("12475,12483,12488,12450,12483,12503") & ".bat first.", 48, "Threads APIAI"
    End If
    WScript.Quit 0
End If

If pyExe = "pyw -3" Then
    cmd = "pyw -3 """ & scriptPath & """"
Else
    pywExe = ToPyw(pyExe)
    cmd = """" & pywExe & """ """ & scriptPath & """"
End If

On Error Resume Next
sh.Run cmd, 0, False
errNum = Err.Number
Err.Clear
On Error GoTo 0

If errNum <> 0 Then
    If fso.FileExists(curDir & "\start_apiai.bat") Then
        sh.Run """" & curDir & "\start_apiai.bat""", 1, False
    End If
End If
