@echo on
SET LOGFILENAME="\\cepemcnt01\software\Scripts\DNS\DNS Server Service\restart700.log"


for /f "tokens=1 delims=," %%i IN (dnsserver700.txt) do (echo %%i) >>%LOGFILENAME% & (sc \\%%i stop DNS) >>%LOGFILENAME%
echo "DNS Server Service Stopped" >>%LOGFILENAME%

sleep 30

for /f "tokens=1 delims=," %%i IN (dnsserver700.txt) do (echo %%i) >>%LOGFILENAME% & (sc \\%%i start DNS) >>%LOGFILENAME%
echo "DNS Server Service Started" >>%LOGFILENAME%

sleep 15

pause
