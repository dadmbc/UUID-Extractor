package com.icf.extractor;

/*

 *   05-23-2022 QRDA-1190, QRDA-1191 Additional code to handle measure observation entries.  
 *                        General code changes to improve readability
 *   01-20-2023 QRDA-1305 Generate population UUIDs according to a pre-set 42574_icfcorporder (rather than as they appear in the input zip files)
 *   01-20-2023           Removed CSV file and truthArray generation.  Never really used
 *   12-17-2024 QRDA-1437 Extend to correctly parse MADiE exports zip file.
 *   01-14-2025 QRDA-1437, Handle various MSROBS entries (for IPOP, DENOM and NUMER populations)
 *                        
 */

import java.io.BufferedInputStream;
import java.io.BufferedOutputStream;
import java.io.File;
import java.io.FileOutputStream;
import java.io.IOException;
import java.nio.file.DirectoryStream;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.Paths;
import java.util.ArrayList;
import java.util.Enumeration;
import java.util.Scanner;
import java.util.zip.ZipEntry;
import java.util.zip.ZipFile;

import javax.xml.parsers.DocumentBuilder;
import javax.xml.parsers.DocumentBuilderFactory;

import org.apache.commons.collections4.map.CaseInsensitiveMap;
import org.apache.poi.ss.usermodel.Sheet;
import org.w3c.dom.Document;
import org.w3c.dom.Node;
import org.w3c.dom.NodeList;

/**
 * This application reads measure xml files from a zip file, collects information about the measure and writes that information to an Excel-formatted spreadsheet.<br>
 * The zip file used as input to this application is provided by Mathmatica or the eCQM Resource Center. <br>
 * It writes two sheets within that spreadsheet. One sheet contains the all the information gleaned from each measure, including the measure population UUIDs.<br>
 * The second sheet is a specially formatted sheet of measure population UUIDs. This sheet is formatted so that it may be cut and pasted into a table in the CMS QRDA IG document which displays the UUIDs.<br><br>
 * 
 * The original version of this application generated a CSV file of data as well. This file was used as a "sanity" check against the original input files. This has since been deprecated and the CSV processing removed.
 * <br><br>
 *  
 * The process:
 * <ul>
 *     <li>Take a measure collection zip file as input, for example EC-eCQM-2022-05.zip. 
 *     <li>The zip file contains a collection of individual measure zip files, e.g.  CMS75v11.zip, CMS129v12.xml, etc...
 *     <li>An individual measure zip file contains several data files that comprise the measure bundle.
 *     <li>This application unpacks the individual zip files onto the filesystem.
 *     <li>The application then looks for an xml file in each unpacked individual measure zip whose base name is the same as the zip file name,  e.g.  CMS75V11.xml
 *     <li>The application opens the xml file and extracts information about the measure such as name, author,  version information etc.
 *     <li>Most importantly, the application extracts all of the measure population UUIDs from the xml file.
 *     <li>Once all of the individual measure xml files have been processed (and the extracted data stored in a list of MeasureInfo objects, one per measure), the application generates an Excel spreadsheet.
 *        <br>(The filename of the generated xls spreadsheet is the base filename of the input zip file, with a timestamp added to the name. For example EC-eCQM-2022-05_MeasureInfo_2023-01-20_123825.xls
 *     <li>The application populates two sheets in the generated spreadsheet:
 *         <ul>
 *         <li>Sheet one contains all of the information extracted for each measure, one measure per row.
 *         <li>Sheet two contains only the population UUIDs extracted for each measure.  The sheet is formatted so that the entire sheet may be cut and pasted into Table 15 in the CMS QRDA III Implementation Guide document.
 *         <br>    (This table, UUID List for eCQM Specifications Eligible Clinicians, is formatted exactly the same as that of sheet two.) Note that the table may not be Table 15, depending on the version of the IG.
 *         <br>    The ability to perform this manual cut/paste operation is the motivation for the development of this application.
 *         </ul>
 *     <li>Finally, the application deletes the unpacked data files and directories it has created. 
 *     </ul>    
 * @author Michael Holck, Dan Donahue
 *
 */
public class Extractor {

	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

	private static final int BUFFER = 2048;
	
	private static ArrayList<MeasureInfo> measures = new ArrayList<MeasureInfo>(); // QRDA-1099 Collect the info gleaned from each measure xml file into MeasureInfo objects.

	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
	
	/**
	 * The application takes one argument which is the pathname to the input measure zip file.
	 * 
	 * @param args The name of the zip file containing measure files to process.
	 */
	public static void main(String[] args) {
		// SanityCheck looking for an argument
		switch (args.length) {
			
			case 0:
				System.out.print("Need zipfile path: ");
				Scanner input = new Scanner(System.in);
				String userInput = input.next();
				args = new String[1];
				args[0] = userInput;
				input.close();
				
			case 1:
				// ExtractAll from the ZIP
				System.out.println("Extracting UUIDs from the measure files from zipfile " + args[0]); // QRDA-1099
				try {
					
					// Initialize directory
					ArrayList<String> dir = new ArrayList<String>();
					dir.add("");
					
					// Create Directory and step into it

					dir.add(makeDir(args[0]));
					
					// Write Files
					writeFiles(args[0], null, dir);
								
					// QRDA-1099  Write an Excel file with two sheets, one containing all the measure info, 
					// the other containing the extracted UUIDs formatted for use in IGs.
					writeExcelFile(args[0]);

					//Delete all extracted files
					clearFiles(Paths.get(makeDir(args[0])));
					
				} catch (Exception e) {
					e.printStackTrace();
				}
				break;
			
			// If there is a second argument, it is for the legacy "sanity check" that is no longer used.
			case 2:
				System.out.println("Sanity check no longer present. A 2nd argument is not required.  Please call with only the sournce input filename as an argument.");
				break;

			default:
				System.out.println("Error: Invalid number of arguments. This Program requires 1 argument that is the filename of the input measures zip file.");
				break;
			
		}
	}
	

	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
	
	private static String makeDir(String string) throws IOException {
		// Creates a directory with the given name.
		ZipEntry entry;
		ZipFile zfile = new ZipFile(string);
		Enumeration<?> e = zfile.entries();
		File dir = new File(zfile.getName().substring(0, zfile.getName().length() - 4));
		int check = 0;

		// Create Directory
		while (e.hasMoreElements()) {
			entry = (ZipEntry) e.nextElement();
			if (entry.isDirectory()) {
				dir = new File(entry.getName());
				dir.mkdir();
				check++;
			}
		}
		if (check == 0) {
			dir.mkdir();
		}

		zfile.close();
		String s = dir.toString() + "/"; 

		return s;
	}

	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
	

	private static void writeFiles(String zip, Sheet sheet, ArrayList<String> dir) throws Exception {
		// Extract the measure files found in the given zip file, and for each xml measure file found, pull the measure info
		BufferedOutputStream dest = null;
		BufferedInputStream is = null;
		ZipEntry entry;
		ZipFile zipfile = new ZipFile(zip);
		Enumeration<?> e = zipfile.entries();  
		System.out.println("    Extracting measure files from: " + zip);
		// 04-28-2022 QRDA-1152 We will only process xml measure files whose name is the same as the zip directory in which it is located, e.g.  "CMS71v12.xml" in the "CMS71v12" zipped directory.
		// So, remember the name of the zipped directory. We'll need it later to compare to filenames...
		String zipDirname = null;
		if (zip.lastIndexOf("/")!= -1) {
			zipDirname= zip.substring(zip.lastIndexOf("/")+1, zip.lastIndexOf("."));
		}
		// System.out.println("       Zipfile base name: " + zipDirname);

		// Cycle through each entry in the zip file, read, and write the entry to the new directory
		while (e.hasMoreElements()) {
			entry = (ZipEntry) e.nextElement();
			if (!entry.isDirectory()) {
				String name = entry.getName().lastIndexOf("/") != -1 ? entry.getName().substring(entry.getName().lastIndexOf("/")+1) : entry.getName();
				
				// Handle case where name is the same zip file with . in front
				if (!name.startsWith(".")) {
				
					is = new BufferedInputStream(zipfile.getInputStream(entry));
					int count;
					byte data[] = new byte[BUFFER];
					FileOutputStream fos = new FileOutputStream(dir.get(dir.size() - 1) + name );
					dest = new BufferedOutputStream(fos, BUFFER);
					while ((count = is.read(data, 0, BUFFER)) != -1) {
						dest.write(data, 0, count);
					}
	
					dest.flush();
					dest.close();
					is.close();
					
					String fileName = entry.getName().substring(entry.getName().indexOf('/')+1, entry.getName().length());
					// System.out.println("        filename: "+fileName);
	
					// Check what kind of file was written
					if ((fileName.substring(fileName.length() - 3, fileName.length())).equals("zip")) {
						// If the written file was a zip file, create a new directory and extract into it
						dir.add(makeDir(dir.get(dir.size()-1) + name));
						writeFiles(dir.get(dir.size() - 2) + name, sheet, dir);
					
					} 
					// else if ((fileName.substring(fileName.length() - 3, fileName.length())).equals("xml") &&
					//		(fileName.substring(0, 3).equals("CMS")) &&
					//		!(fileName.substring(fileName.length() - 7, fileName.length())).equals("XML.xml")) {
					// 04-28-2022  QRDA-1152 If we are looking at an xml file, and the filename is the same as the zipped directory name in which it resides, then process it as a measure info xml file...
					else if ((fileName.substring(fileName.length() - 3, fileName.length())).equals("xml") && zipDirname != null && fileName.startsWith(zipDirname)) 
					{
						// If the written file was an xml file but NOT the SIMPLEXML.xml file, Parse the xml file and pull the desired information
						pullXmlInfo(dir.get(dir.size() - 1) + name, dir);
					}
				}
			}
		}
		// Step back up the directory tree
		dir.remove(dir.size() - 1);
		zipfile.close();
	}

	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
	

	private static String[] pullXmlInfo(String filename, ArrayList<String> dir) throws Exception {
		// QRDA-1099 Create a measure info object for this info
		// (Some day, we'll only use the measureInfo instances, and not write the csv file (csvLine objects.)  That day is 1-20-2023.
		// QRDA-1190, QRDA-1191 Handle measure observation entries.  Enhanced code changes to improve readability
		
		System.out.println("       Pulling measure info from: " + filename);
		MeasureInfo measureInfo = new MeasureInfo();
		measures.add(measureInfo);
		
		// Create a DOM doc and NodeList of the xml file
		DocumentBuilderFactory dbf = DocumentBuilderFactory.newInstance();
		DocumentBuilder db = dbf.newDocumentBuilder(); 
		Document doc = db.parse(new File(dir.get(dir.size() - 3) + filename));
		
		// QRDA-1190, QRDA-1191 Renamed node list variables to better clarify which node list(s) we are working with. (e.g. changed 'nl' to 'documentNodes', etc.)...
		
		//Find the specific pieces of information and save in csvLine
		NodeList documentNodes = doc.getElementsByTagName("QualityMeasureDocument").item(0).getChildNodes();
		
		for(int niterator = 0; niterator < documentNodes.getLength(); niterator++){
			switch (documentNodes.item(niterator).getNodeName()) {
			case "author":
				processAuthor(documentNodes.item(niterator), measureInfo);
				break;
				case "subjectOf":
					processSubjectOf(documentNodes.item(niterator), measureInfo);
					break;
					
				case "component":
					NodeList componentNodes = documentNodes.item(niterator).getChildNodes();
					int checkStrat = 1;
					for (int i = 0; i < componentNodes.getLength(); i++){
						if(componentNodes.item(i).getNodeName().equals("populationCriteriaSection")){
							checkStrat = processPopulationCriteria(componentNodes.item(i), checkStrat, measureInfo);
						}
						else if(componentNodes.item(i).getNodeName().equals("measureObservationSection")){
							processMeasureObservation(componentNodes.item(i), measureInfo);
						}
						
					}
					break;
				
				case "title":
					measureInfo.setName(documentNodes.item(niterator).getAttributes().getNamedItem("value").getNodeValue()); // QRDA-1099
					break;
				
				case "text":
					measureInfo.setDescription(documentNodes.item(niterator).getAttributes().getNamedItem("value").getNodeValue()); // QRDA-1099
					break;
				
				case "versionNumber":
				    // Change: 10-14-2020, DD
				    // versionNumber value is of the form "major.minor.sub" in the xml file. We want the major token.
				    String ver = documentNodes.item(niterator).getAttributes().getNamedItem("value").getNodeValue();  // e.g. "3.1.001, or "10.1.000"
					String[] tokens = ver.split("\\.");
					measureInfo.setVersion(tokens[0]); // QRDA-1099
					break;
				
				case "id":
					measureInfo.setVersionSpecificID(documentNodes.item(niterator).getAttributes().getNamedItem("root").getNodeValue()); // QRDA-1099
					break;
					
				case "setId":
					measureInfo.setVersionNeutralID(documentNodes.item(niterator).getAttributes().getNamedItem("root").getNodeValue()); // QRDA-1099
					break;
					
				default: 
					break;
			}
			
		}
		measureInfo.generatePopulationData();
		return null; //csvLine;
	}

	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
	

	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
	
	private static void clearFiles(Path dir) throws IOException{
		
		// Create a DirectoryStream of the contents of the directory
		DirectoryStream<Path> stream = Files.newDirectoryStream(dir);
		
		for(Path file: stream){
			if(Files.isDirectory(file)){
				clearFiles(file);
			} else {
				Files.delete(file);
			}
		}
		try {
			Files.delete(dir);
		}
		catch (Exception e) { // QRDA-1099
			// Note: This is a java.nio.file.DirectoryNotEmptyException: exception
			//       But, this dir is already empty, so not sure why the error is happening. Safe to ignore, though.
			System.err.println("Error in clearFiles() while deleting directory:"  + e.getMessage() + " (You can safely manually delete this directory.)");
		}
	}

	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------	
	
	// QRDA-1099  Write an excel file containing two sheets: one containing all the info gathered for each measure, 
	//            and one that contains the UUID info for each measure, formatted so that it can be cut/pasted as-is into the appropriate IG
	private  static void writeExcelFile(String zipfileName) {
		String baseName = zipfileName.substring(0,zipfileName.lastIndexOf("."));
		WorkbookManager wbm= new WorkbookManager(baseName);
		wbm.populate(measures);
		wbm.write();
	}

	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
	
	
	// QRDA-1190, QRDA-1191 Helper function to return attribute value from a node, or null if none exists
	private static String getNodeAttribute(Node node, String attName) {
		if (node.hasAttributes()) { 
			Node att = node.getAttributes().getNamedItem(attName);
			if (att != null) {
				return att.getNodeValue();
			}
		}
		return  null;
	}

	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
	
	
	// QRDA-1190, QRDA-1191 Helper function to return true if a node's attribute equals the given test value, otherwise false.
	private static boolean nodeAttributeEquals(Node node, String attName, String test) {
		String val = getNodeAttribute(node,attName);
		return (val != null) ? val.equals(test) : false;
	}
	

	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
	
	// Read the data in the given subjectOf node to get the CMS number, CBE number and scoring method, if present. 
	// Sets the appropriate field in the given measureInfo object.
	private static void processSubjectOf(Node subjectOf, MeasureInfo measureInfo) {
		/*
		  A subjectOf entry in a measure xml file looks like the following:
		  
		  <subjectOf>
			<measureAttribute>
   			<code nullFlavor="OTH">
      			<originalText value="eCQM Identifier (Measure Authoring Tool)"/>
   			</code>
   			<value mediaType="text/plain" value="871" xsi:type="ED"/>
			</measureAttribute>
		 </subjectOf>
			 ...
		 */

		boolean found = false;
		String head = "";
		NodeList subjectOfNodes = subjectOf.getChildNodes();
		for (int i = 0; i < subjectOfNodes.getLength(); i++) {
			if (subjectOfNodes.item(i).getNodeName().equals("measureAttribute")) {
				NodeList measureAttNodes = subjectOfNodes.item(i).getChildNodes();
				for (int j = 0; j < measureAttNodes.getLength(); j++) {
					if (measureAttNodes.item(j).getNodeName().equals("code") && measureAttNodes.item(j).hasChildNodes()) {
						NodeList measureCodeNodes = measureAttNodes.item(j).getChildNodes();
						for (int k = 0; k < measureCodeNodes.getLength(); k++) {
							String nodeName = measureCodeNodes.item(k).getNodeName();
							String nodeValueAtt = getNodeAttribute(measureCodeNodes.item(k),"value");
							//System.out.println("nodeValueAtt: " + nodeValueAtt);
							if ((nodeName.equals("originalText") || nodeName.equals("displayName")) && measureCodeNodes.item(k).hasAttributes()) {
								switch (nodeValueAtt) {
								    case "CMS ID":   // MADiE exports use "CMS ID"  QRDA-1437
									case "eMeasure Identifier (Measure Authoring Tool)":
									case "eCQM Identifier (Measure Authoring Tool)" :
										found = true;
										head = "CMS";
										break;
									case "CBE Number":
										found = true;
										head = "CBE";
										break;
									case "Measure Scoring" :
										found = true;
										head = "Measure Scoring";
									}
							} 
						}
					} 
					else if (measureAttNodes.item(j).getNodeName().equals("value") && found == true) {
						if(head.equals("Measure Scoring")){
							//csvLine[fileHeader.indexOf(head)] = measureAttNodes.item(j).getAttributes().getNamedItem("code").getNodeValue();
							measureInfo.setScoring(measureAttNodes.item(j).getAttributes().getNamedItem("code").getNodeValue()); // QRDA-1099
						} else if (!measureAttNodes.item(j).getAttributes().getNamedItem("value").getNodeValue().equals("Not Applicable")){
							String val = measureAttNodes.item(j).getAttributes().getNamedItem("value").getNodeValue();
							//csvLine[fileHeader.indexOf(head)] = val;
							switch (head) {
								case "CMS" : measureInfo.setCMS(val); break; // QRDA-1099
								case "CBE" : measureInfo.setCBE(val); break; // QRDA-1099
							}
						} 
					}
				}
			}
		}
	}
	

	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
	
	// Read the data in the given author node to collect the author name and sets the author field in the given measureInfo.  
	// If the author name is already present (from a previous author node), then append this author name to the existing one.
	private static void processAuthor(Node author, MeasureInfo measureInfo) {
		/*
		 An author entry in a measure xml file looks like the following:
		 
		  <author>
		      <responsibleParty classCode="ASSIGNED">
		         <representedResponsibleOrganization classCode="ORG" determinerCode="INSTANCE">
		            <id>
		               <item root="83e9797c-adec-4446-8c35-3ffd5d981c66"/>
		            </id>
		            <name>
		               <item>
		                  <part value="PCPI(R) Foundation (PCPI[R])"/>
		               </item>
		            </name>
		         </representedResponsibleOrganization>
		      </responsibleParty>
		   </author>
		   ...
		 */
		NodeList partys = author.getChildNodes();
		for (int i=0; i < partys.getLength(); i++) {
			if (partys.item(i).getNodeName().equals("responsibleParty")) {
				NodeList orgs = partys.item(i).getChildNodes();
				for (int j = 0; j < orgs.getLength(); j++) {
					if (orgs.item(j).getNodeName().equals("representedResponsibleOrganization")) {
						NodeList names = orgs.item(j).getChildNodes();
						for (int k = 0; k < names.getLength(); k++) {
							if (names.item(k).getNodeName().equals("name")) {
								NodeList items = names.item(k).getChildNodes();
								for (int L = 0; L < items.getLength(); L++) {
									if (items.item(L).getNodeName().equals("item")) {
										NodeList parts = items.item(L).getChildNodes();
										for (int m = 0; m < parts.getLength(); m++) {
											if (parts.item(m).getNodeName().equals("part")) {
												measureInfo.addAuthor(getNodeAttribute(parts.item(m), "value"));
											}
										}
										
									}
								}
								
							}
						}
					}
				}
			}
		}
	}

	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
	
	// Reads the population data (UUIDs) from the given component node and adds them to the the given measureInfo object.
	private static int processPopulationCriteria (Node component, int checkStrat, MeasureInfo measureInfo) {
		/*  A population criteria component entry in the measure xml file looks like the following:
		 
		 <component>
		       <populationCriteriaSection>
		         <templateId>
		            <item extension="2017-08-01" root="2.16.840.1.113883.10.20.28.2.7"/>
		         </templateId>
		         <id extension="PopulationCriteria1" root="83718ADA-45DA-4E55-8A14-15D534E51915"/>
		         <code code="57026-7" codeSystem="2.16.840.1.113883.6.1"/>
		         <title value="Population Criteria Section"/>
		         <text/>
		         <component typeCode="COMP">
		            <initialPopulationCriteria classCode="OBS" moodCode="EVN">
		               <id extension="initialPopulation" root="B9A39277-3AAA-4531-AF48-E9B075D23FEE"/>
		               <code code="IPOP" codeSystem="2.16.840.1.113883.5.4" codeSystemName="Act Code"/>
		               <precondition typeCode="PRCN">
		                  <criteriaReference classCode="OBS" moodCode="EVN">
		                     <id extension="HospitalHarmHyperglycemiainHospitalizedPatients.&quot;Initial Population&quot;"
		                         root="EA07F6C1-5D00-4BD3-885B-5CE35C2C0517"/>
		                  </criteriaReference>
		               </precondition>
		            </initialPopulationCriteria>
		         </component>
		         ...
		      </populationCriteriaSection>
		 </component<

		 */
		NodeList populationNodes = component.getChildNodes();
		String num1 = "9";
		int check = 0;
		for(int j = 0; j < populationNodes.getLength(); j++){
			
			if(populationNodes.item(j).getNodeName().equals("id") && populationNodes.item(j).hasAttributes() && check == 0){
				String extension = getNodeAttribute(populationNodes.item(j), "extension");
				num1 = extension.substring(extension.length()-1 , extension.length());
				j = 0;
				check = 1;
				checkStrat = 1;
			} else if (populationNodes.item(j).getNodeName().equals("component") && populationNodes.item(j).hasAttributes() && check == 1){
				String guid = "GUID";
				String code = "";
				boolean sde = false;
				NodeList populationComponentNodes = populationNodes.item(j).getChildNodes();
				
				for(int k = 0; k < populationComponentNodes.getLength(); k++){
					String nodeName = populationComponentNodes.item(k).getNodeName();
					switch (nodeName){
						
						case "initialPopulationCriteria":
							NodeList ipopNodes = populationComponentNodes.item(k).getChildNodes();
							
							for(int l = 0; l < ipopNodes.getLength(); l++){
								if(ipopNodes.item(l).getNodeName().equals("id") && ipopNodes.item(l).hasAttributes()){
									guid = getNodeAttribute(ipopNodes.item(k), "root"); // ipopNodes.item(k).getAttributes().getNamedItem("root").getNodeValue();
								}
								else if (ipopNodes.item(l).getNodeName().equals("code") && ipopNodes.item(l).hasAttributes()) {
									code = getNodeAttribute(ipopNodes.item(l),"code");
								}
							}
							// csvLine[fileHeader.indexOf("IPP " + num1 + " ID")] = guid;
							measureInfo.addPopulation( code, num1, guid, -1); // QRDA-1099
							break;
						
						case "denominatorCriteria":
							NodeList denomNodes = populationComponentNodes.item(k).getChildNodes();
							
							for(int l = 0; l < denomNodes.getLength(); l++){
								if(denomNodes.item(l).getNodeName().equals("id") && denomNodes.item(l).hasAttributes()){
									guid = getNodeAttribute(denomNodes.item(k),"root");
								}
								else if (denomNodes.item(l).getNodeName().equals("code") &&denomNodes.item(l).hasAttributes()) {
									code = getNodeAttribute(denomNodes.item(l),"code");
								}
							}
							// csvLine[fileHeader.indexOf("Denom " + num1 + " ID")] = guid;
							measureInfo.addPopulation( code, num1, guid, -1); // QRDA-1099
							break;
							
						case "denominatorExclusionCriteria":
							NodeList denomExclNodes = populationComponentNodes.item(k).getChildNodes();
							
							for(int l = 0; l < denomExclNodes.getLength(); l++){
								if(denomExclNodes.item(l).getNodeName().equals("id") && denomExclNodes.item(l).hasAttributes()){
									guid = getNodeAttribute(denomExclNodes.item(l), "root");
								}
								else if (denomExclNodes.item(l).getNodeName().equals("code") && denomExclNodes.item(l).hasAttributes()) {
									code = getNodeAttribute(denomExclNodes.item(l),"code");
								}
							}
							// csvLine[fileHeader.indexOf("Denom Excl " + num1 + " ID")] = guid;
							measureInfo.addPopulation( code, num1, guid, -1); // QRDA-1099
							break;
							
						case "denominatorExceptionCriteria":
							NodeList denomExcepNodes = populationComponentNodes.item(k).getChildNodes();
							
							for(int l = 0; l < denomExcepNodes.getLength(); l++){
								if(denomExcepNodes.item(l).getNodeName().equals("id") && denomExcepNodes.item(l).hasAttributes()){
									guid = getNodeAttribute( denomExcepNodes.item(l), "root");
								}
								else if (denomExcepNodes.item(l).getNodeName().equals("code") && denomExcepNodes.item(l).hasAttributes()) {
									code = getNodeAttribute(denomExcepNodes.item(l),"code");
								}
								
							}
							// csvLine[fileHeader.indexOf("Denom Excep " + num1 + " ID")] = guid;
							measureInfo.addPopulation( code, num1, guid, -1); // QRDA-1099
							break;
							
						case "numeratorCriteria":
							NodeList numerNodes = populationComponentNodes.item(k).getChildNodes();
							
							for(int l = 0; l < numerNodes.getLength(); l++){
								if(numerNodes.item(l).getNodeName().equals("id") && numerNodes.item(l).hasAttributes()){
									guid = getNodeAttribute(numerNodes.item(l),"root");
								}
								else if (numerNodes.item(l).getNodeName().equals("code") && numerNodes.item(l).hasAttributes()) {
									code = getNodeAttribute(numerNodes.item(l),"code");
								}
							}
							// csvLine[fileHeader.indexOf("Num " + num1 + " ID")] = guid;
							measureInfo.addPopulation( code, num1, guid, -1); // QRDA-1099
							break;
						
						// QRDA-1099 QRDA-1074 Handle numerator exclusions
						case "numeratorExclusionCriteria":
							NodeList numerExclNodes = populationComponentNodes.item(k).getChildNodes();
							
							for(int l = 0; l < numerExclNodes.getLength(); l++){
								if(numerExclNodes.item(l).getNodeName().equals("id") && numerExclNodes.item(l).hasAttributes()){
									guid = getNodeAttribute(numerExclNodes.item(l), "root");
								}
								else if (numerExclNodes.item(l).getNodeName().equals("code") && numerExclNodes.item(l).hasAttributes()) {
									code = getNodeAttribute(numerExclNodes.item(l),"code");
								}
							}
							// csvLine[fileHeader.indexOf("Num Excl " + num1 + " ID")] = guid;
							measureInfo.addPopulation( code, num1, guid, -1); // QRDA-1099
							break;
						
						// QRDA-1099 QRDA-1074 Handle numerator exceptions
						case "numeratorExceptionCriteria":
							NodeList numerExcepNodes = populationComponentNodes.item(k).getChildNodes();
							
							for(int l = 0; l < numerExcepNodes.getLength(); l++){
								if(numerExcepNodes.item(l).getNodeName().equals("id") && numerExcepNodes.item(l).hasAttributes()){
									guid = getNodeAttribute(numerExcepNodes.item(l), "root");
								}
								else if (numerExcepNodes.item(l).getNodeName().equals("code") && numerExcepNodes.item(l).hasAttributes()) {
									code = getNodeAttribute(numerExcepNodes.item(l),"code");
								}
							}
							// csvLine[fileHeader.indexOf("Num Excep " + num1 + " ID")] = guid;
							measureInfo.addPopulation( code, num1, guid, -1); // QRDA-1099
							break;

						case "measurePopulationCriteria":
							NodeList measurePopNodes = populationComponentNodes.item(k).getChildNodes();
							
							for(int l = 0; l < measurePopNodes.getLength(); l++){
								if(measurePopNodes.item(l).getNodeName().equals("id") && measurePopNodes.item(l).hasAttributes()){
									guid = getNodeAttribute(measurePopNodes.item(l),"root");
								}
								else if (measurePopNodes.item(l).getNodeName().equals("code") && measurePopNodes.item(l).hasAttributes()) {
									code = getNodeAttribute(measurePopNodes.item(l),"code");
								}
							}
							// csvLine[fileHeader.indexOf("Measure Population ID")] = guid;
							measureInfo.setMeasurePopulationID(guid); // QRDA-1099
							measureInfo.addPopulation( code, num1, guid, -1); 
						break;
						case "measurePopulationExclusionCriteria":
							NodeList measurePopExNodes = populationComponentNodes.item(k).getChildNodes();
							
							for(int l = 0; l < measurePopExNodes.getLength(); l++){
								if(measurePopExNodes.item(l).getNodeName().equals("id") && measurePopExNodes.item(l).hasAttributes()){
									guid = getNodeAttribute(measurePopExNodes.item(l),"root");
								}
								else if (measurePopExNodes.item(l).getNodeName().equals("code") && measurePopExNodes.item(l).hasAttributes()) {
									code = getNodeAttribute(measurePopExNodes.item(l),"code");
								}
							}
							//// csvLine[fileHeader.indexOf("Measure Population Exclusion ID")] = guid;
							//measureInfo.setMeasurePopulationID(guid); // QRDA-1099
							measureInfo.addPopulation( code, num1, guid, -1); 
						break;

						case "stratifierCriteria":
							NodeList stratNodes = populationComponentNodes.item(k).getChildNodes();
							for(int l = 0; l < stratNodes.getLength(); l++){
								if(stratNodes.item(l).getNodeName().equals("id") && stratNodes.item(l).hasAttributes()){
									guid = getNodeAttribute(stratNodes.item(l),"root");
								} 
								if (stratNodes.item(l).getNodeName().equals("code") && stratNodes.item(l).hasAttributes()) {
									code = getNodeAttribute(stratNodes.item(l),"code");
								}
								else if(stratNodes.item(l).getNodeName().equals("component")){
									sde = true;
								}
							}
							if(sde == false){
								// csvLine[fileHeader.indexOf("Stratum " + checkStrat + "-" + num1 + " ID")] = guid;
								measureInfo.addPopulation( code, num1, guid, checkStrat); // QRDA-1099
							}
							sde = false;
							checkStrat++;
							break;
							
						default:
							break;
					}
				}
				
			}
		}
		return checkStrat;
	}

	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
	
	// Reads the measure observation UUID from the given component node and adds it to the given measureInfo 
	static private void processMeasureObservation(Node component,  MeasureInfo measureInfo) {
		// Measure Observation section  (QRDA-1190, QRDA-1191)
		/*  A measure observation component in a measure xml file looks like the following:
		 
		    <component>
		        <measureObservationSection>
			         <templateId>
			            <item extension="2018-05-01" root="2.16.840.1.113883.10.20.28.2.4"/>
			         </templateId>
			         <id extension="MeasureObservations" root="B198D4BB-B8D3-402A-9A4C-8D48FE2AA9B9"/>
			         <code code="57027-5" codeSystem="2.16.840.1.113883.6.1" codeSystemName="LOINC"/>
			         <title value="Measure Observation Section"/>
			         <text/>
			         <!--Definition for Measure Observation 6-->
			         <definition>
			            <measureObservationDefinition classCode="OBS" moodCode="DEF">
			               <id extension="SUM Of Denominator Observations"  root="2C0D56D2-CE4F-4486-85F1-2B2DF629AC08"/>
			               <code code="AGGREGATE" codeSystem="2.16.840.1.113883.5.4"/>
			               <value nullFlavor="DER" xsi:type="INT">
			                  <expression value="HospitalHarmHyperglycemiainHospitalizedPatients.&quot;Denominator Observations&quot;"/>
			               </value>
			               <methodCode>
			                  <item code="SUM" codeSystem="2.16.840.1.113883.5.84"/>
			               </methodCode>
			               <component typeCode="COMP">
			                  <criteriaReference classCode="OBS" moodCode="EVN">
			                     <id extension="denominator" root="0BE677E4-C6FD-4A1E-AC96-4F5471D52593"/>
			                  </criteriaReference>
			               </component>
			            </measureObservationDefinition>
			         </definition>
			         ...
			    </measureObservationSection>
		  </component>
		  
		 */
		System.out.println("\nProcessing Measure Observation Section....");
		NodeList measureObsSectionNodes = component.getChildNodes();
		String guid = "";
		String popType = "";
		String popUUID = "";
		int num = 0;
		for(int j = 0; j < measureObsSectionNodes.getLength(); j++) {
			Node measureSectionKid = measureObsSectionNodes.item(j);
			if (measureSectionKid.getNodeName().equals("definition") ){
				guid = "";
				popType = "";
				popUUID = "";
				
				num++;
				NodeList measureDefinitionNodes = measureSectionKid.getChildNodes();
				for(int k = 0; k < measureDefinitionNodes.getLength(); k++){
					Node definitionKid = measureDefinitionNodes.item(k);
					if (definitionKid.getNodeName().equals("measureObservationDefinition")) {
						NodeList measureObservationDefinitionChildNodes = definitionKid.getChildNodes();
						for (int l=0; l < measureObservationDefinitionChildNodes.getLength(); l++) {
							Node measureObservationDefinitionKid = measureObservationDefinitionChildNodes.item(l);
							switch (measureObservationDefinitionKid.getNodeName()) {
								case "id" :
									guid = getNodeAttribute(measureObservationDefinitionKid, "root");
									break;
								case "component" :
									NodeList componentKids = measureObservationDefinitionKid.getChildNodes(); 
									for (int m = 0; m< componentKids.getLength(); m++) {
										Node componentKid = componentKids.item(m);
										if(componentKid.getNodeName().equals("criteriaReference")) {
											NodeList criteriaReferenceKids = componentKids.item(m).getChildNodes();
											for (int n = 0; n < criteriaReferenceKids.getLength(); n++) {
												Node referenceKid = criteriaReferenceKids.item(n);
												if (referenceKid.getNodeName().equals("id") ) {
													popType = getNodeAttribute(referenceKid,"extension");
													popUUID = getNodeAttribute(referenceKid,"root"); // QRDA-1437,  QRDA-1466 this uuid determines the population set that this MSRPOBS uuid belongs. 
												}
											}
										}
									}
									break;
								default: break;
							}
						}

					}
					
				}
				// QRDA-1437,  QRDA-1466 Add the measure observation definition data to our measureInfo object for later processing...
				// Find the population set that this new UUID should go in by finding the set containing the criteriaReference UUID
				Integer nnn = measureInfo.getPopulationSetNumContainingUUID(popUUID);
				// But, if the criteriaReference uuid is not found (nnn < 0 ), just use the current population set number. 
				if (nnn < 0) {
					nnn = num;
				}
				// QRDA-1437,  QRDA-1466 There are different MSROBS entries:  IPOP, NUMER and DENOM observations.
				String msrObType = "MSROBS";
				switch (popType) {
					case "measurePopulation": msrObType += " IPOP"; break;  // ... or should this just be "MSROBS" instead?
					case "numerator": msrObType += " NUMER"; break;
					case "denominator" : msrObType += " DENOM"; break;
				}
				measureInfo.addPopulation(msrObType, nnn+"", guid, -1);
			}
		}
	}

	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
	

}
