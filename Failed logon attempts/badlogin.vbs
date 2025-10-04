'***************************************************************************
' 
' File:     badauths.vbs
' Created:    June 2002
' Version:     1.3
'
' This script will pull a list of all Domain Controllers from a given domain
' and then pull the number of bad authentications for a given user from each 
' domain controller. It should be noted that it does not care about the 
' physical logins, only the number of times the users credentials were used against 
' a domain controller. The account name should be the users login name.
'
' Changes from 1.0 to 1.1
' Changed script so that you no longer have to use the users LDAP name on the
' command line, you can now use the users login name.
'
' Changes from 1.1 to 1.2
' Fixed bug when value in CN data was not in format expected. Added better error
' to tell when a user has never authenticated against a particular server.
'
' Changes from 1.2 to 1.3
' Changed script so that it does not care where in the AD structure the user object
' is located. 
'
' Usage: cscript badauths.vbs loginname
'
' Author: Adrian Mink
'
'***************************************************************************

Option Explicit
'On Error Resume Next
dim userName
dim strDN
dim badLoginCount
dim concat
dim obj
dim thing
dim dcArray(40)                         'For Holding DC Names
dim counter
dim oConnection
dim oCommand
dim oRoot
dim strDomain
dim strPath
dim strQuery
dim strQuery2
dim oResults
dim oResults2
dim LDAPUser
dim sPosition
dim sLeftSide
Dim sRightSide
dim sDomController
dim strUsersContainer


if wscript.arguments.count <>1 then
wscript.echo "Syntax error. Usage: cscript badauths.vbs loginname"
wscript.quit (5555)
end if

userName = wscript.arguments(0)
'strDn = wscript.arguments(0)

Set oConnection = CreateObject("ADODB.Connection")
Set oCommand = CreateObject("ADODB.Command")
oConnection.Provider = "ADsDSOObject"
oConnection.Open = "Active Directory Provider"
Set oCommand.ActiveConnection = oConnection

Set oRoot = GetObject("LDAP://RootDSE")
strDomain = oRoot.Get("DefaultNamingContext")



concat="LDAP://OU=Domain Controllers," & strDomain 'DN for Domain Controllers
set obj=GetObject(concat)

for each thing in obj
counter=0
strQuery = "SELECT distinguishedName FROM 'LDAP://" & strDomain & "'WHERE sAMAccountName = '" & userName & "'"
oCommand.CommandText = strQuery
Set oResults = oCommand.Execute
strDN = oResults.Fields("distinguishedName")
strPath = thing.name & ".cag.conagrafoods.net/" & strDN
'Remove the initial CN= from the distinguished name, put it back in strPath.
sPosition = InStr(1, strPath, "=", 1)
strPath = Mid(strPath, sPosition +1)
Set LDAPUser = GetObject("LDAP://" & strPath)
badLoginCount = LDAPUser.badPwdCount
if badLoginCount = "" then
wscript.echo userName & " has never authenticated against " & thing.cn & "."
else
wscript.echo userName & " on " & thing.cn & " has had " & badLoginCount & " bad login attempts."
end if
counter=counter+1
next 
