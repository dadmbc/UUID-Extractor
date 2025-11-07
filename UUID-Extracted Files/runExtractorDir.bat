rem Run the UUID Extractor jar on every .zip file located in the given directory.
rem Example usage:   runExtractorDir.bat .\2026


@echo off
setlocal

if "%~1"=="" (
    echo No target directory provided
    echo Usage: %0 [directory]
    exit /b 1
)

set "baseDir=%~1"

rem Loop through all .json files in the base directory
for %%F in ("%baseDir%\*.zip") do (
    
    rem Run the extractor with the full pathname of the .zip 
    java -jar "C:\ICF-work\Dev\UUID-Extractor\icfGit\UUID-Extractor\target\Extractor-1.0-jar-with-dependencies.jar" "%%F"
)

endlocal