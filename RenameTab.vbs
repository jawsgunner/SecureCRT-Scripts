# $language = "VBScript"
# $interface = "1.0"

' Title: RenameTab
' Author: Josh Lowe (josh.lowe@ontariotechu.ca)
' Last Updated: Oct 20, 2026
' Description: Rename the current SecureCRT tab using the hostname in the
'              current Cisco or Linux CLI prompt.
' Instructions: Run within SecureCRT (Script > Run), or assign to a button.


' True if ch is whitespace to Python (str.isspace). VBScript's Trim and \s
' cover fewer characters, so this list is used to match Python exactly.
Function IsPyWhitespace(ch)
    Select Case AscW(ch)
        Case 9, 10, 11, 12, 13, 28, 29, 30, 31, 32, 133, 160, 5760, _
             8192, 8193, 8194, 8195, 8196, 8197, 8198, 8199, 8200, 8201, 8202, _
             8232, 8233, 8239, 8287, 12288
            IsPyWhitespace = True
        Case Else
            IsPyWhitespace = False
    End Select
End Function


' Same as Python's text.strip()
Function PyStrip(text)
    Dim first, last
    first = 1
    last = Len(text)
    Do While first <= last
        If Not IsPyWhitespace(Mid(text, first, 1)) Then Exit Do
        first = first + 1
    Loop
    Do While last >= first
        If Not IsPyWhitespace(Mid(text, last, 1)) Then Exit Do
        last = last - 1
    Loop
    PyStrip = Mid(text, first, last - first + 1)
End Function


' Turns Python-only whitespace into a plain space so VBScript's \s sees it.
' Only used for matching; the hostname itself never contains whitespace.
Function ForMatching(text)
    Dim i, ch, result
    result = ""
    For i = 1 To Len(text)
        ch = Mid(text, i, 1)
        If IsPyWhitespace(ch) And ch <> vbCr And ch <> vbLf Then ch = " "
        result = result & ch
    Next
    ForMatching = result
End Function


' Returns the first match of pattern in text, or Nothing if there is none.
Function FirstMatch(pattern, text)
    Dim rx, matches
    Set rx = New RegExp
    rx.Pattern = pattern
    Set matches = rx.Execute(text)
    If matches.Count > 0 Then
        Set FirstMatch = matches(0)
    Else
        Set FirstMatch = Nothing
    End If
End Function


' Returns the hostname, or "" if none was found.
Function HostnameFromPrompt(ByVal prompt)
    Dim rx, m
    HostnameFromPrompt = ""

    ' Remove ANSI color sequences if they appear in the captured text.
    Set rx = New RegExp
    rx.Pattern = Chr(27) & "\[[0-?]*[ -/]*[@-~]"
    rx.Global = True
    prompt = ForMatching(PyStrip(rx.Replace(prompt, "")))

    ' Login prompts, such as PC-C login:
    Set m = FirstMatch("^([A-Za-z0-9_.-]+)\s+login:\s*$", prompt)
    If Not m Is Nothing Then
        HostnameFromPrompt = m.SubMatches(0)
        Exit Function
    End If

    ' Common Linux/Unix prompts (check before the Cisco pattern):
    ' user@server:~$
    ' root@server:/etc#
    ' [user@server ~]$
    ' user@server ~ %
    Set m = FirstMatch("(?:^|\s|\[)([A-Za-z0-9_.-]+)@([A-Za-z0-9_.-]+)" & _
                       "(?=[:\]$#%>]|\s)" & _
                       "[^\r\n]*[$#%>]\s*$", prompt)
    If Not m Is Nothing Then
        HostnameFromPrompt = m.SubMatches(1)
        Exit Function
    End If

    ' Linux prompts without a username: PC-B:~$ or PC-B:/etc#
    Set m = FirstMatch("^([A-Za-z0-9_.-]+):(?:~|/)[^\r\n]*[$#%>]\s*$", prompt)
    If Not m Is Nothing Then
        HostnameFromPrompt = m.SubMatches(0)
        Exit Function
    End If

    ' Cisco-style prompts:
    ' SW-CORE-01#
    ' SW-CORE-01>
    ' SW-CORE-01(config)#
    Set m = FirstMatch("^([A-Za-z0-9_.-]+)(?:\([^)]+\))?[#>]\s*$", prompt)
    If Not m Is Nothing Then
        HostnameFromPrompt = m.SubMatches(0)
        Exit Function
    End If
End Function


Sub Main
    Dim tab, screen, row, prompt, hostname
    Set tab = crt.GetScriptTab
    Set screen = tab.Screen

    If Not tab.Session.Connected Then
        crt.Dialog.MessageBox "No active connection."
        Exit Sub
    End If

    ' Read the current CLI prompt from the screen.
    row = screen.CurrentRow
    prompt = PyStrip(screen.Get(row, 1, row, screen.Columns))
    hostname = HostnameFromPrompt(prompt)

    If hostname <> "" Then
        tab.Caption = hostname
    Else
        crt.Dialog.MessageBox _
            "Could not detect hostname from:" & vbLf & prompt _
            & vbLf & vbLf & "Run this script at an empty command prompt. " _
            & "The prompt must include the hostname."
    End If
End Sub
