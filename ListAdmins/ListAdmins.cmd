@echo on

for /f "tokens=1 delims=," %%i IN (server.txt) do ntuser -s %%i GROUP SHOW administrators >>ListAdmins.log

