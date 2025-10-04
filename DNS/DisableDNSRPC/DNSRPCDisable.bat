Echo on
REM This script is to be used for Disabling RPC for DNS

SET LOGFILENAME="\\cepemcnt01\software\scripts\dns\disablednsrpc\\DNSRPCDisable.log"
SET RETURNCODE=%ERRORLEVEL%

echo ################################################################## >>%LOGFILENAME%

reg import \\cepemcnt01\software\scripts\dns\disablednsrpc\dnsrpcdisable.reg

NET STOP DNS
NET START DNS

echo %COMPUTERNAME% >>%LOGFILENAME%


echo ################################################################## >>%LOGFILENAME%