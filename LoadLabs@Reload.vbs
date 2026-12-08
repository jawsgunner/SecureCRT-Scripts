# $language = "VBScript"
# $interface = "1.0"

' Load labs after reload
' Run at: "Would you like to enter the initial configuration dialog? [yes/no]:"

Sub Main
    Dim screen, lab, found
    Set screen = crt.GetScriptTab.Screen

    lab = Trim(crt.Dialog.Prompt("Enter the lab (e.g. 3a or 3a-R1):", "TSHOOT"))
    If lab = "" Then Exit Sub   ' Cancel pressed

    screen.Synchronous = True

    ' 1. Skip the setup dialog
    screen.Send "n" & vbCr

    ' 2. "terminate autoinstall? [yes]:" -> Enter (some devices skip this)
    found = screen.WaitForStrings(Array("[yes]:", "RETURN"), 120)
    If found = 0 Then
        screen.Synchronous = False
        crt.Dialog.MessageBox "Didn't see the setup prompts. " & _
                              "Run this at the [yes/no] prompt after a reload."
        Exit Sub
    End If
    If found = 1 Then
        screen.Send vbCr
        screen.WaitForString "RETURN", 120
    End If

    ' 3. "Press RETURN to get started!" -> Enter
    screen.Send vbCr

    ' 4. User exec -> privileged exec
    screen.WaitForString ">", 120
    screen.Send "en" & vbCr
    screen.WaitForString "#", 120

    ' 5. Type the start of the filename, Tab completes the rest
    screen.Send "copy flash:/TSHOOT/Lab" & lab & vbTab
    If Not screen.WaitForString(".txt", 5) Then
        screen.Synchronous = False
        crt.Dialog.MessageBox "Tab couldn't complete Lab" & lab & ". " & _
                              "Fix the command on the line by hand."
        Exit Sub
    End If

    ' 6. Copy it into the running-config and accept the destination prompt
    screen.Send " run" & vbCr
    screen.WaitForString "Destination filename", 120
    screen.Send vbCr

    screen.Synchronous = False
End Sub
