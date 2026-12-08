# $language = "VBScript"
# $interface = "1.0"

' Load labs at user exec
' Run at the user exec prompt, e.g. "Switch>"

Sub Main
    Dim screen, lab
    Set screen = crt.GetScriptTab.Screen

    lab = Trim(crt.Dialog.Prompt("Enter the lab (e.g. 3a or 3a-R1):", "TSHOOT"))
    If lab = "" Then Exit Sub   ' Cancel pressed

    screen.Synchronous = True

    ' 1. User exec -> privileged exec
    screen.Send "en" & vbCr
    If Not screen.WaitForString("#", 10) Then
        screen.Synchronous = False
        crt.Dialog.MessageBox "Didn't reach the privileged prompt (#). " & _
                              "Run this at the user exec prompt (>)."
        Exit Sub
    End If

    ' 2. Type the start of the filename, Tab completes the rest
    screen.Send "copy flash:/TSHOOT/Lab" & lab & vbTab
    If Not screen.WaitForString(".txt", 5) Then
        screen.Synchronous = False
        crt.Dialog.MessageBox "Tab couldn't complete Lab" & lab & ". " & _
                              "Fix the command on the line by hand."
        Exit Sub
    End If

    ' 3. Copy it into the running-config and accept the destination prompt
    screen.Send " run" & vbCr
    screen.WaitForString "Destination filename", 120
    screen.Send vbCr

    screen.Synchronous = False
End Sub
