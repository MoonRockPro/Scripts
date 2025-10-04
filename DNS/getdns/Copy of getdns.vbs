Const ForReading = 1
Const ForWriting = 2


Set objServers = CreateObject("Scripting.Dictionary")
Set objFSO = CreateObject("Scripting.FileSystemObject")
Set objInFile = objFSO.OpenTextFile("servers.txt", ForReading)

Set objFSO = CreateObject("Scripting.FileSystemObject")
Set objOutFile = objFSO.OpenTextFile("getdns.log", ForWriting, True)


i = 0
Do Until objInFile.AtEndOfStream 
    strNextLine = objInFile.Readline
    objServers.Add i, strNextLine
    i = i + 1
Loop

For Each objItem in objServers
    strComputer = objServers.Item(objItem)
    Set objWMIService = GetObject("winmgmts:" _
        & "{impersonationLevel=impersonate}!\\" & strComputer & "\root\cimv2")

    Set colAdapters = objWMIService.ExecQuery _
        ("SELECT * FROM Win32_NetworkAdapterConfiguration WHERE IPEnabled = True")
 
    n = 1
    objOutFile.WriteLine (strComputer)
    For Each objAdapter in colAdapters
       objOutFile.WriteLine (" " & objAdapter.Description)
       If Not IsNull(objAdapter.DNSServerSearchOrder) Then
          For i = 0 To UBound(objAdapter.DNSServerSearchOrder)
             objOutFile.WriteLine (" " & objAdapter.DNSServerSearchOrder(i))
          Next
       End If
 
       n = n + 1
 
    Next

    objOutFile.WriteLine (vbCrLf)

Next

Function WMIDateStringToDate(utcDate)
   WMIDateStringToDate = CDate(Mid(utcDate, 5, 2)  & "/" & _
       Mid(utcDate, 7, 2)  & "/" & _
           Left(utcDate, 4)    & " " & _
               Mid (utcDate, 9, 2) & ":" & _
                   Mid(utcDate, 11, 2) & ":" & _
                      Mid(utcDate, 13, 2))

End Function

