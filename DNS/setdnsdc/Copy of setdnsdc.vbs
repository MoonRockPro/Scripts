' setdnsdc.vbs
' Author: Matt Bogues
'
' This Script uses WMI to set the DNS IP addresses from a list of
' Domain Controllers
'
' This script uses 2 input files. The list of servers must be contained 
' in a file named dclist.txt and that file must exist in the same 
' location as the script.
'
' This second file is setdnsdc.txt.  This file must contain the secondary
' DNS server IP address.  The primary will be set to it's own IP address.
' This file must also be in the same location as the script
'
' 2 ouput files are generated.  Successfull completion is logged to setdnsdc.log.
' Errors are logged to setdnsdcerr.log
'
' Script execution
'
' Open a command prompt and change to the directory where the script is.
' type cscript setdnsdc.vbs to execute the script


On Error Resume Next
Const ForReading = 1
Const ForWriting = 2

Set objServers = CreateObject("Scripting.Dictionary")
Set objFSO = CreateObject("Scripting.FileSystemObject")
Set objInFile = objFSO.OpenTextFile("dclist.txt", ForReading)

Set objAddresses = CreateObject("Scripting.Dictionary")
Set objFSO = CreateObject("Scripting.FileSystemObject")
Set objInFile2 = objFSO.OpenTextFile("setdnsdc.txt", ForReading)

Set objFSO = CreateObject("Scripting.FileSystemObject")
Set objOutFile = objFSO.OpenTextFile("setdnsdc.log", ForWriting, True)

Set objFSO = CreateObject("Scripting.FileSystemObject")
Set objOutFile2 = objFSO.OpenTextFile("setdnsdcERR.log", ForWriting, True)

i = 0
Do Until objInFile.AtEndOfStream 
    strNextLine = objInFile.Readline
    objServers.Add i, strNextLine
    i = i + 1
Loop

DNSAddress2 = objInfile2.Readline

For Each objItem in objServers
    strComputer = objServers.Item(objItem)
    Set objWMIService = GetObject("winmgmts:" _
        & "{impersonationLevel=impersonate}!\\" & strComputer & "\root\cimv2")
    if err.number <> 0 Then 
	objOutFile2.WriteLine (strComputer & " - Unable to access")
    Else

        Set colAdapters = objWMIService.ExecQuery _
            ("SELECT * FROM Win32_NetworkAdapterConfiguration WHERE IPEnabled = True")
 
        For Each objAdapter in colAdapters
            DNSAddress1 = objAdapter.IPAddress(0)
            arrDNSServers = Array(DNSAddress1, DNSAddress2)
            objAdapter.SetDNSServerSearchOrder(arrDNSServers)
            if err.number <> 0 Then objOutFile2.WriteLine (strComputer & " - Unable to set DNS")
	    Wscript.StdOut.Write(".")
        Next
        objOutFile.Writeline (strComputer & " - Completed successfully")
    End if
Next

Function WMIDateStringToDate(utcDate)
   WMIDateStringToDate = CDate(Mid(utcDate, 5, 2)  & "/" & _
       Mid(utcDate, 7, 2)  & "/" & _
           Left(utcDate, 4)    & " " & _
               Mid (utcDate, 9, 2) & ":" & _
                   Mid(utcDate, 11, 2) & ":" & _
                      Mid(utcDate, 13, 2))

Wscript.echo ("Set DNS completed")
End Function