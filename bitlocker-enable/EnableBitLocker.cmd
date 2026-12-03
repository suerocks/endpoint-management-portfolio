@echo off
manage-bde -protectors -add C: -tpm
manage-bde -on C:
exit /b 0
