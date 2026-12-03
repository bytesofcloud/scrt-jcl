# $language = "VBScript"
# $interface = "1.0"
'
' SecureCRT host import (VBScript version, uses SecureCRT's built-in engine).
' Updates each session's Hostname/IP and SSH port from a CSV.
'
' CSV columns (header row required):
'     Alias,Name,Service,PrivAddr,PrivPort,PubAddr,PubPort,Url,Username,Password
'
' Run it from SecureCRT (Script > Run...), or unattended from a command line:
'     SecureCRT.exe /SCRIPT "C:\path\import_hosts.vbs" /ARG "C:\path\JCL-Sandbox-Resources.csv"
' Optional extra /ARG values (in any order after the CSV path):
'     private      use PrivAddr/PrivPort instead of PubAddr/PubPort
'     dryrun       report what would change, write nothing
'     nocreate     skip rows that have no matching session instead of creating one
'     quiet        no message boxes (for scheduled / unattended runs)
'     exit         close SecureCRT when done, unless a tab is still connected
'     folder=X     session folder for new sessions and first lookup (default below)
'     hostvm       also import HostVM-SSH rows (root SSH to the VM hosting a device)
'                  as separate sessions named <Alias>-HostVM. Skipped by default so
'                  they never overwrite the device's own SSH session.
'
' Passwords from the CSV are never written to sessions. Usernames are only
' filled in on sessions that are being created, or whose username is blank. The
' username is taken from the Url column (e.g. "sshclient root@host port") when it
' has one, since that is the login the lab portal actually uses, else from Username.
' A log is written next to the CSV as <csvname>-import.log.

Option Explicit

' ---------------- settings (command-line /ARGs override these) ----------------
Const SESSION_FOLDER = "JCL-Sandbox"   ' "" to use the top-level Sessions folder
Const USE_PRIVATE = False              ' False = PubAddr/PubPort, True = PrivAddr/PrivPort
Const CREATE_MISSING = True            ' create a session when no match exists
Const DRY_RUN = False
Const SSH_SERVICES = "|ssh|ssh2|"      ' Service values (lower-case) that get imported
Const HOSTVM_SERVICE = "hostvm-ssh"    ' imported only with the hostvm option
Const HOSTVM_SUFFIX = "-HostVM"        ' session name suffix for HostVM rows
Const IMPORT_HOSTVM = False
' ------------------------------------------------------------------------------

Const BAD_NAME_CHARS = "\:*?""<>|"

Dim g_fso, g_log, g_index
Dim o_csv, o_private, o_dryrun, o_create, o_quiet, o_folder, o_hostvm, o_exit

Sub Main()
    RunImport
    If o_exit Then
        If Not HasConnectedTab() Then crt.Quit
    End If
End Sub

' True when any SecureCRT tab is connected, so 'exit' never closes a session in use.
Function HasConnectedTab()
    Dim i
    HasConnectedTab = False
    For i = 1 To crt.GetTabCount
        If crt.GetTab(i).Session.Connected Then
            HasConnectedTab = True
            Exit Function
        End If
    Next
End Function

Sub RunImport()
    Set g_fso = CreateObject("Scripting.FileSystemObject")
    ParseArgs

    If o_csv = "" Then
        If o_quiet Then Exit Sub
        o_csv = crt.Dialog.FileOpenDialog("Select the host CSV to import", "Open", "", _
                                          "CSV Files (*.csv)|*.csv||")
        If o_csv = "" Then Exit Sub
    End If

    Dim logPath, modeText, rows, header, summary
    logPath = StripExt(o_csv) & "-import.log"
    Set g_log = g_fso.OpenTextFile(logPath, 8, True, -1)   ' append, Unicode

    If o_private Then modeText = "private" Else modeText = "public"
    If o_dryrun Then modeText = modeText & ", DRY RUN"
    WriteLog "=== import " & o_csv & " (" & modeText & " addresses) ==="

    Dim errText
    errText = ReadCsv(o_csv, header, rows)
    If errText <> "" Then
        WriteLog "ERROR reading CSV: " & errText
        g_log.Close
        If Not o_quiet Then crt.Dialog.MessageBox "Could not read the CSV:" & vbCrLf & errText
        Exit Sub
    End If
    If rows.Count = 0 Then
        WriteLog "CSV has a header but no data rows; nothing to do."
        g_log.Close
        If Not o_quiet Then crt.Dialog.MessageBox "The CSV has no data rows, so nothing was imported."
        Exit Sub
    End If

    summary = ImportRows(header, rows)
    WriteLog summary
    g_log.Close

    If Not o_quiet Then
        Dim prefix
        prefix = ""
        If o_dryrun Then prefix = "DRY RUN. "
        crt.Dialog.MessageBox prefix & "Import finished: " & summary & vbCrLf & vbCrLf & "Log: " & logPath
    End If
End Sub

' ------------------------------------------------------------------ arguments
Sub ParseArgs()
    o_csv = "": o_private = USE_PRIVATE: o_dryrun = DRY_RUN: o_create = CREATE_MISSING
    o_quiet = False: o_folder = SESSION_FOLDER: o_hostvm = IMPORT_HOSTVM: o_exit = False

    Dim i, a, low
    For i = 0 To crt.Arguments.Count - 1
        a = Trim(crt.Arguments(i))
        low = LCase(a)
        If low = "private" Then
            o_private = True
        ElseIf low = "public" Then
            o_private = False
        ElseIf low = "dryrun" Then
            o_dryrun = True
        ElseIf low = "nocreate" Then
            o_create = False
        ElseIf low = "quiet" Then
            o_quiet = True
        ElseIf low = "hostvm" Then
            o_hostvm = True
        ElseIf low = "exit" Then
            o_exit = True
        ElseIf Left(low, 7) = "folder=" Then
            o_folder = TrimSlashes(Trim(Mid(a, 8)))
        ElseIf o_csv = "" Then
            o_csv = Replace(a, """", "")
        End If
    Next
End Sub

' ------------------------------------------------------------------ CSV
' Returns "" on success, else an error message. header: Dictionary of column -> index.
' rows: Dictionary of CSV line number -> array of fields.
Function ReadCsv(path, ByRef header, ByRef rows)
    Dim text, lines, i, fields, j, line, required, col, missing

    Set header = CreateObject("Scripting.Dictionary")
    header.CompareMode = 1   ' case-insensitive
    Set rows = CreateObject("Scripting.Dictionary")

    If Not g_fso.FileExists(path) Then
        ReadCsv = "file not found: " & path
        Exit Function
    End If

    text = ReadUtf8(path)
    text = Replace(text, vbCrLf, vbLf)
    text = Replace(text, vbCr, vbLf)
    lines = Split(text, vbLf)
    If UBound(lines) < 0 Then
        ReadCsv = "file is empty"
        Exit Function
    End If

    fields = ParseCsvLine(lines(0))
    For j = 0 To UBound(fields)
        col = Trim(fields(j))
        If col <> "" And Not header.Exists(col) Then header.Add col, j
    Next

    missing = ""
    For Each col In Array("Alias", "Name", "Service", "PrivAddr", "PrivPort", "PubAddr", "PubPort")
        If Not header.Exists(col) Then missing = missing & ", " & col
    Next
    If missing <> "" Then
        ReadCsv = "CSV is missing column(s): " & Mid(missing, 3)
        Exit Function
    End If

    For i = 1 To UBound(lines)
        line = lines(i)
        If Trim(Replace(line, ",", "")) <> "" Then
            rows.Add i + 1, ParseCsvLine(line)
        End If
    Next
    ReadCsv = ""
End Function

Function ReadUtf8(path)
    Dim stm
    Set stm = CreateObject("ADODB.Stream")
    stm.Type = 2            ' text
    stm.Charset = "utf-8"   ' also strips a UTF-8 BOM
    stm.Open
    stm.LoadFromFile path
    ReadUtf8 = stm.ReadText(-1)
    stm.Close
End Function

' Splits one CSV line, honoring "quoted, fields" and "" escapes.
Function ParseCsvLine(line)
    Dim result(), n, i, ch, cur, inQ
    n = 0: cur = "": inQ = False
    ReDim result(0)
    i = 1
    Do While i <= Len(line)
        ch = Mid(line, i, 1)
        If inQ Then
            If ch = """" Then
                If Mid(line, i + 1, 1) = """" Then
                    cur = cur & """"
                    i = i + 1
                Else
                    inQ = False
                End If
            Else
                cur = cur & ch
            End If
        ElseIf ch = """" Then
            inQ = True
        ElseIf ch = "," Then
            ReDim Preserve result(n)
            result(n) = cur
            n = n + 1
            cur = ""
        Else
            cur = cur & ch
        End If
        i = i + 1
    Loop
    ReDim Preserve result(n)
    result(n) = cur
    ParseCsvLine = result
End Function

Function Field(header, fields, col)
    Field = ""
    If header.Exists(col) Then
        If header(col) <= UBound(fields) Then Field = Trim(fields(header(col)))
    End If
End Function

' ------------------------------------------------------------------ import
Function ImportRows(header, rows)
    Dim addrCol, portCol, nUpd, nNew, nSame, nSkip, nErr, done, lineNo, f
    Dim label, service, suffix, host, portTxt, port, keys(1), k, user, cfg, path, target
    Dim oldHost, oldPort, name, errMsg

    If o_private Then
        addrCol = "PrivAddr": portCol = "PrivPort"
    Else
        addrCol = "PubAddr": portCol = "PubPort"
    End If

    Set g_index = IndexSessions()
    Set done = CreateObject("Scripting.Dictionary")
    done.CompareMode = 1
    nUpd = 0: nNew = 0: nSame = 0: nSkip = 0: nErr = 0

    For Each lineNo In rows.Keys
        f = rows(lineNo)
        label = Field(header, f, "Alias")
        If label = "" Then label = Field(header, f, "Name")
        If label = "" Then label = "(row " & lineNo & ")"
        errMsg = ""

        Do   ' single-pass loop so "Exit Do" acts like "continue"
            service = LCase(Field(header, f, "Service"))
            suffix = ""
            If service = HOSTVM_SERVICE And o_hostvm Then
                suffix = HOSTVM_SUFFIX
                label = label & suffix
            ElseIf InStr(SSH_SERVICES, "|" & service & "|") = 0 Or service = "" Then
                nSkip = nSkip + 1
                WriteLog "line " & lineNo & " " & label & ": skipped, Service is '" & Field(header, f, "Service") & "'"
                Exit Do
            End If

            host = Field(header, f, addrCol)
            portTxt = Field(header, f, portCol)
            If portTxt = "" Then portTxt = "22"
            If host = "" Then
                nSkip = nSkip + 1
                WriteLog "line " & lineNo & " " & label & ": skipped, " & addrCol & " is empty"
                Exit Do
            End If
            If Not IsWholeNumber(portTxt) Then
                errMsg = "port '" & portTxt & "' is not a number"
                Exit Do
            End If
            port = CLng(portTxt)
            If port < 1 Or port > 65535 Then
                errMsg = "port " & port & " out of range"
                Exit Do
            End If

            keys(0) = SafeName(Field(header, f, "Alias"))
            keys(1) = SafeName(Field(header, f, "Name"))
            For k = 0 To 1
                If keys(k) <> "" Then keys(k) = keys(k) & suffix
            Next
            user = RowUsername(header, f)

            errMsg = FindSession(keys, cfg, path)
            If errMsg <> "" Then Exit Do

            If cfg Is Nothing And Not o_create Then
                nSkip = nSkip + 1
                WriteLog "line " & lineNo & " " & label & ": no matching session, skipped (nocreate)"
                Exit Do
            End If

            If path <> "" Then
                target = path
            Else
                name = keys(0)
                If name = "" Then name = keys(1)
                If name = "" Then
                    errMsg = "no Alias or Name to name the new session"
                    Exit Do
                End If
                If o_folder <> "" Then target = o_folder & "/" & name Else target = name
            End If

            If done.Exists(target) Then
                nSkip = nSkip + 1
                WriteLog "line " & lineNo & " " & label & ": skipped, " & target & " was already set by line " & done(target)
                Exit Do
            End If
            done.Add target, lineNo

            If cfg Is Nothing Then
                WriteLog "line " & lineNo & " " & label & ": CREATE " & target & " -> " & host & ":" & port
                If Not o_dryrun Then
                    errMsg = CreateSession(target, host, port, user)
                    If errMsg <> "" Then Exit Do
                End If
                nNew = nNew + 1
                Exit Do
            End If

            oldHost = cfg.GetOption("Hostname")
            oldPort = CLng(cfg.GetOption("[SSH2] Port"))
            If oldHost = host And oldPort = port Then
                nSame = nSame + 1
                WriteLog "line " & lineNo & " " & label & ": " & target & " unchanged (" & host & ":" & port & ")"
                Exit Do
            End If
            WriteLog "line " & lineNo & " " & label & ": UPDATE " & target & " " & oldHost & ":" & oldPort & _
                     " -> " & host & ":" & port
            If Not o_dryrun Then
                errMsg = UpdateSession(cfg, host, port, user)
                If errMsg <> "" Then Exit Do
            End If
            nUpd = nUpd + 1
        Loop While False

        If errMsg <> "" Then
            nErr = nErr + 1
            WriteLog "line " & lineNo & " " & label & ": ERROR " & errMsg
        End If
    Next

    ImportRows = nUpd & " updated, " & nNew & " created, " & nSame & " unchanged, " & _
                 nSkip & " skipped, " & nErr & " errors"
End Function

Function CreateSession(target, host, port, user)
    Dim cfg
    On Error Resume Next
    Set cfg = crt.OpenSessionConfiguration("Default")
    cfg.SetOption "Protocol Name", "SSH2"
    cfg.SetOption "Hostname", host
    cfg.SetOption "[SSH2] Port", port
    If user <> "" Then cfg.SetOption "Username", user
    cfg.Save target
    If Err.Number <> 0 Then CreateSession = Err.Description Else CreateSession = ""
    On Error GoTo 0
End Function

Function UpdateSession(cfg, host, port, user)
    On Error Resume Next
    cfg.SetOption "Hostname", host
    cfg.SetOption "[SSH2] Port", port
    If user <> "" Then
        If cfg.GetOption("Username") = "" Then cfg.SetOption "Username", user
    End If
    cfg.Save
    If Err.Number <> 0 Then UpdateSession = Err.Description Else UpdateSession = ""
    On Error GoTo 0
End Function

' Login user: from "sshclient user@host port ..." in Url if present, else Username.
Function RowUsername(header, f)
    Dim url, parts
    url = Trim(Field(header, f, "Url"))
    Do While InStr(url, "  ") > 0
        url = Replace(url, "  ", " ")
    Loop
    parts = Split(url, " ")
    If UBound(parts) >= 1 Then
        If LCase(parts(0)) = "sshclient" And InStr(parts(1), "@") > 1 Then
            RowUsername = Left(parts(1), InStr(parts(1), "@") - 1)
            Exit Function
        End If
    End If
    RowUsername = Field(header, f, "Username")
End Function

' ------------------------------------------------------------------ session lookup
' Sets cfg/path to the first existing session matching any key (cfg = Nothing if none).
' Returns "" or an error message when a name is ambiguous.
Function FindSession(keys, ByRef cfg, ByRef path)
    Dim k, candidates, c, hits
    Set cfg = Nothing
    path = ""
    FindSession = ""
    For Each k In keys
        If k <> "" Then
            If o_folder <> "" Then
                candidates = Array(o_folder & "/" & k, k)
            Else
                candidates = Array(k)
            End If
            For Each c In candidates
                Set cfg = TryOpen(c)
                If Not cfg Is Nothing Then
                    path = c
                    Exit Function
                End If
            Next
            If g_index.Exists(LCase(k)) Then
                hits = Split(g_index(LCase(k)), "|")
                If UBound(hits) = 0 Then
                    Set cfg = TryOpen(hits(0))
                    If Not cfg Is Nothing Then
                        path = hits(0)
                        Exit Function
                    End If
                ElseIf UBound(hits) > 0 Then
                    FindSession = "'" & k & "' matches several sessions: " & Join(hits, ", ")
                    Exit Function
                End If
            End If
        End If
    Next
End Function

Function TryOpen(p)
    Dim cfg
    Set cfg = Nothing
    On Error Resume Next
    Set cfg = crt.OpenSessionConfiguration(p)
    If Err.Number <> 0 Then Set cfg = Nothing
    Err.Clear
    On Error GoTo 0
    Set TryOpen = cfg
End Function

' lower-case session name -> "path1|path2" (paths relative to the Sessions folder)
Function IndexSessions()
    Dim idx, root
    Set idx = CreateObject("Scripting.Dictionary")
    root = SessionsDir()
    If root <> "" Then WalkSessions g_fso.GetFolder(root), "", idx
    Set IndexSessions = idx
End Function

Sub WalkSessions(folder, rel, idx)
    Dim f, subF, base, key, p
    For Each f In folder.Files
        If LCase(g_fso.GetExtensionName(f.Name)) = "ini" And Left(f.Name, 2) <> "__" Then
            base = g_fso.GetBaseName(f.Name)
            key = LCase(base)
            If rel = "" Then p = base Else p = rel & "/" & base
            If idx.Exists(key) Then idx(key) = idx(key) & "|" & p Else idx.Add key, p
        End If
    Next
    For Each subF In folder.SubFolders
        If rel = "" Then p = subF.Name Else p = rel & "/" & subF.Name
        WalkSessions subF, p, idx
    Next
End Sub

Function SessionsDir()
    Dim sh, cfgPath, cand, found
    found = ""
    Set sh = CreateObject("WScript.Shell")
    On Error Resume Next
    cfgPath = sh.RegRead("HKCU\Software\VanDyke\SecureCRT\Config Path")
    If Err.Number = 0 And cfgPath <> "" Then
        cand = sh.ExpandEnvironmentStrings(cfgPath) & "\Sessions"
        If g_fso.FolderExists(cand) Then found = cand
    End If
    Err.Clear
    On Error GoTo 0
    If found = "" Then
        cand = sh.ExpandEnvironmentStrings("%APPDATA%\VanDyke\Config\Sessions")
        If g_fso.FolderExists(cand) Then found = cand
    End If
    SessionsDir = found
End Function

' ------------------------------------------------------------------ helpers
Function SafeName(s)
    Dim i, ch, out
    out = ""
    For i = 1 To Len(s)
        ch = Mid(s, i, 1)
        If InStr(BAD_NAME_CHARS, ch) > 0 Then out = out & "_" Else out = out & ch
    Next
    SafeName = Trim(out)
End Function

Function IsWholeNumber(s)
    Dim i
    IsWholeNumber = (Len(s) > 0 And Len(s) <= 9)
    For i = 1 To Len(s)
        If InStr("0123456789", Mid(s, i, 1)) = 0 Then IsWholeNumber = False
    Next
End Function

Function TrimSlashes(s)
    Dim t
    t = s
    Do While Len(t) > 0 And (Left(t, 1) = "/" Or Left(t, 1) = "\")
        t = Mid(t, 2)
    Loop
    Do While Len(t) > 0 And (Right(t, 1) = "/" Or Right(t, 1) = "\")
        t = Left(t, Len(t) - 1)
    Loop
    TrimSlashes = t
End Function

Function StripExt(p)
    Dim dot, slash
    dot = InStrRev(p, ".")
    slash = InStrRev(p, "\")
    If dot > slash And dot > 0 Then StripExt = Left(p, dot - 1) Else StripExt = p
End Function

Sub WriteLog(msg)
    g_log.WriteLine Year(Now) & "-" & Right("0" & Month(Now), 2) & "-" & Right("0" & Day(Now), 2) & " " & _
                    FormatDateTime(Now, 4) & ":" & Right("0" & Second(Now), 2) & "  " & msg
End Sub
