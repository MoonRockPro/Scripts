@echo on

for /f "eol=; tokens=1" %%i IN (qserver.txt) do (
  delprof /C:\\%%i <h:\scripts\yes.txt
  	
  )