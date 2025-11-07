# UUID-Extractor
Project for extracting out the UUID for the measures and population IDs for QRDA using HQMF measures

/***************************************/
What it does:
/***************************************/
If only one file is passed to the program as an argument, the program will recursively unzip, locate all *.xml files, and seek out all the GUIDs contained within. It will then write the GUIDs to a file along with the ID numbers.
 
If two files are supplied, the first file is intended to be the zip file containing the GUIDs and the
second is assumed to be an Excel file sent from the DECC teams. In this case the program acts on the zip file in the same manner as above
but it also parses the Excel document and compares the values. It then writes a second file of TRUE/FALSE values indicating which elements matched and which failed to match.

NOTE: The this program compares the GUID spreadsheet it creates against the GUID spreadsheet created by the DECC team in a “cell - by - cell” fashion. They MAY NOT be formatted the same and thus may not false negatives may be recorded.

In both cases intermediate files are written and subsequently deleted. This is a necessary part of dealing with zip files.

/***************************************/
Building the jar file
/***************************************/
The maven build will build the source and generate the jar with dependencies to use and copy it to the dist directory.

In the command line type "mvn clean install” without the quotes.

The copy your zip file to the dist directory alongside the jar file and then execute the jar

/*****************************************/
How to make it work:
/***************************************/
To run,

Make sure Java is installed on the computer. If it isn’t download and install Java.

Place the *.zip file containing the measures, and the Excel file from the DECC team in the same directory.

Open a terminal and navigate the dist directory.

In the command line type "java -jar Extractor-1.0-jar-with-dependencies.jar *.zip *.xlsx" (no quotation marks, replace * with filename).

/******************************************/
Typical Errors
/***************************************/

1.	Java is not installed or not installed properly. This would be indicated by an error message referring to ‘java’.
a.	In this case make sure that the Java Developers Kit has been installed and system variables are set properly.
2.	Command was not typed properly OR files were typed out-of-order (*.zip must come before *.xlsx). This would be indicated by an pre-execution error indicating something other than ‘java’ OR “Extracting: ...”
a.	Type the command properly.
3.	Measure format has changed OR number of population definitions has increased. This would be indicated by program abortion (program begins to run but crashes prematurely).
a.	Correct the source code.

/******************************************/
Example: Using a MAC
/***************************************/

Download Execute.jar AND the GUID folder AND the Excel file from the DECC team into the standard downloads directory. Make sure the filenames do NOT include any spaces.

Open a terminal : LaunchPad (F4) > “Other” > “Terminal”

Navigate to the downloads folder : type into the terminal prompt “cd Downloads” (no quotes)

Run the program : In the terminal prompt type "java -jar Extractor-1.0-jar-with-dependencies.jar *.zip *.xlsx" (no quotation marks, replace * with filename)

/******************************************/
Example: Using Windows
/***************************************/

Download Execute.jar AND the GUID folder AND the Excel file from the DECC team into the standard downloads directory. Make sure the filenames do NOT include any spaces.

Open a terminal : Start Menu > type “cmd” into the search box > open “cmd.exe”

Navigate to the downloads folder : type into the terminal prompt “cd Downloads” (no quotes)

Run the program : In the terminal prompt type " java -jar Extractor-1.0-jar-with-dependencies.jar *.zip *.xlsx " (no quotation marks, replace * with filename)


/******************************************/
How to Analyze the results:
/***************************************/
Once completed two files should appear in the directory, "EP_Measures.csv" and "TruthFile.csv"

To further ease reading, import both files into the Excel document as new sheets. (“Menu” > “Data” > “Get External Data” > “Import text file” > open the *.csv file, ensure that “delimited” is selected on the first prompt (click “next”), ensure “tab” is selected on the second prompt (click “finish”))

Under the "TruthFile" sheet, select all cells (click just left of the ‘A’ cell title), open the “Format” menu from the menu bar > click “+” to add a rule (bottom left) >  from the top-most (Style) drop down select “classic” > “Format only cells that contain” from the next drop-down > “Cell value” from the next drop-down > “equal to” from the next drop-down > type “FALSE” (no quotes) into the field > click “ok” > click “ok” again. Any cells containing the word FALSE should now be highlighted.

The NQF and Measure columns will likely contain some FALSE entries (this is ok).

The CMS column should NEVER disagree (any disagreement means the program is NOT working and needs to be re-written, NOT user error).

The Measure Scoring column will likely not exist on the DECC excel file (they will likely have Measure Type, which is useless information). Measure Scoring refers to the type of measure (continuous variable, proportion, etc.).

REGARDING STRATA: The strata are recorded in the form “Stratum #1-#2 ID”. The numbers (represented by #1 and #2) refer to the stratification number and the population number, respectively. Example: “Stratum 3-2 ID” refers to the 3rd stratification criterion for the 2nd population defined in the measure.

 
 ENJOY!

