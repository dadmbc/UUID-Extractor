# UUID-Extractor
Project for extracting out the UUID for the measures and population IDs for QRDA using HQMF measures

/***************************************/
What it does:
/***************************************/ 
  
  This application reads measure xml files from a zip file, collects information about the measure and writes that information to an Excel-formatted spreadsheet.<br>
  The zip file used as input to this application is usually provided by Mathematica or the eCQM Resource Center.<br>
  It writes two sheets within that spreadsheet. One sheet contains the all the information gleaned from each measure, including the measure population UUIDs.<br>
  The second sheet is a specially formatted sheet of measure population UUIDs. This sheet is formatted so that it may be cut and pasted into a table in the CMS QRDA IG document which displays the UUIDs.<br><br>
  
  The original version of this application generated a CSV file of data as well. This file was used as a "sanity" check against the original input files. This has since been deprecated and the CSV processing removed.
  <br><br>
   
  The process:
  <ul>
      <li>Take a measure collection zip file as input, for example EC-eCQM-2022-05.zip. 
      <li>The zip file contains a collection of individual measure zip files, e.g.  CMS75v11.zip, CMS129v12.xml, etc...
      <li>An individual measure zip file contains several data files that comprise the measure bundle.
      <li>This application unpacks the individual zip files onto the filesystem.
      <li>The application then looks for an xml file in each unpacked individual measure zip whose base name is the same as the zip file name,  e.g.  CMS75V11.xml
      <li>The application opens the xml file and extracts information about the measure such as name, author,  version information etc.
      <li>Most importantly, the application extracts all of the measure population UUIDs from the xml file.
      <li>Once all of the individual measure xml files have been processed (and the extracted data stored in a list of MeasureInfo objects, one per measure), the application generates an Excel spreadsheet.
         <br>(The filename of the generated xls spreadsheet is the base filename of the input zip file, with a timestamp added to the name. For example EC-eCQM-2022-05_MeasureInfo_2023-01-20_123825.xls
      <li>The application populates two sheets in the generated spreadsheet:
          <ul>
          <li>Sheet one contains all of the information extracted for each measure, one measure per row.
          <li>Sheet two contains only the population UUIDs extracted for each measure.  The sheet is formatted so that the entire sheet may be cut and pasted into Table 15 in the CMS QRDA III Implementation Guide document.
          <br>    (This table, UUID List for eCQM Specifications Eligible Clinicians, is formatted exactly the same as that of sheet two.) Note that the table may not be Table 15, depending on the version of the IG.
          <br>    The ability to perform this manual cut/paste operation is the motivation for the development of this application.
          </ul>
      <li>Finally, the application deletes the unpacked data files and directories it has created. 
      </ul>    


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
/******************************************/
Once completed, an Excel formatted file will appear in the directory with the name "<InputZipFilename>_MeasureInfo_<yyyy-MM-dd_hhmmss>.xls"

Open that file in Excel.  There will be two sheets in this workbook:  "Measures" and "IG Table Format". The "Measures" sheet contains all the info gleaned from the individual measure xml files by the application.  The "IG Table Format" sheet contains a subset of the measure information, formatted to match the measure UUID table typically provided in the implementation guide (IG) for QRDA III data files. (For example, see the CMS 2021 QRDA III IG at: 
https://ecqi.healthit.gov/sites/default/files/2021-CMS-QRDA-III-Eligible-Clinicians-and-EP-IG-v1.3.pdf  
Search for Table 14 on page 45)

REGARDING STRATA: The strata are recorded in the form “Stratum #1-#2 ID”. The numbers (represented by #1 and #2) refer to the stratification number and the population number, respectively. Example: “Stratum 3-2 ID” refers to the 3rd stratification criterion for the 2nd population defined in the measure.  Note that for the first set of population strata, that is,  Stratum #1, only the stratification number is shown. 

To examine the "TruthFile" data generated, please see the "How to Analyze the legacy results:" section below.3rd stratification criterion for the 2nd population defined in the measure.



