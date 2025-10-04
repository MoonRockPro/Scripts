' ClearDNSCache.vbs
' Author: Matt Bogues
'
' This Script uses WMI clear the DNS cache from a list of DNS servers.
' 
' This script uses 1 input file. The list of DNS servers must be contained 
' in a file named servers.txt and that file must exist in the same 
' location as the script.
'
' 2 ouput files are generated.  Successful completion is logged to ClearDNSCache.log.
' Errors are logged to ClearDNSCacheERR.log
'
' Script execution
'
' Open a command prompt and change to the directory where the script is.
' type cscript ClearDNSCache.vbs to execute the script

On Error Resume Next
Const ForReading = 1
Const ForWriting = 2

Set objServers = CreateObject("Scripting.Dictionary")
Set objFSO = CreateObject("Scripting.FileSystemObject")
Set objInFile = objFSO.OpenTextFile("servers.txt", ForReading)

Set objFSO = CreateObject("Scripting.FileSystemObject")
Set objOutFile = objFSO.OpenTextFile("ClearDNSCache.log", ForWriting, True)

Set objFSO = CreateObject("Scripting.FileSystemObject")
Set objOutFile2 = objFSO.OpenTextFile("ClearDNSCacheERR.log", ForWriting, True)

i = 0
Do Until objInFile.AtEndOfStream 
    strNextLine = objInFile.Readline
    objServers.Add i, strNextLine
    i = i + 1
Loop

For Each objItem in objServers
    strComputer = objServers.Item(objItem)
    Set objWMIService = GetObject("winmgmts:" _
        & "{impersonationLevel=impersonate}!\\" & strComputer & "\root\MicrosoftDNS")
    if err.number <> 0 Then 
	objOutFile2.WriteLine (strComputer & " - Unable to access, error number: " & err.number)
    Else
        Set colItems = objWMIService.ExecQuery("Select * From MicrosoftDNS_Cache")
        For Each objDNS in colItems
            objDNS.ClearCache()
            if err.number <> 0 Then objOutFile2.WriteLine (strComputer & _
                " - Unable to clear cache, error number:" & err.number)
	    Wscript.StdOut.Write(".")
        Next
        objOutFile.Writeline (strComputer & " - Completed successfully")
    End if
Next
Wscript.echo ("Clear cache completed")