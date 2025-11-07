package com.icf.extractor;
/*
 * New file for one-step version of the program.
 * 
 * QRDA-1099
 * 
 * 01-20-2023 QRDA-1305 Added column for measure author data
 */

import java.io.File;
import java.io.FileOutputStream;
import java.text.SimpleDateFormat;
import java.util.ArrayList;
import java.util.Date;
import java.util.HashMap;

import org.apache.poi.ss.usermodel.Cell;
import org.apache.poi.ss.usermodel.CellStyle;
import org.apache.poi.ss.usermodel.HorizontalAlignment;
import org.apache.poi.ss.usermodel.Row;
import org.apache.poi.ss.usermodel.Sheet;
import org.apache.poi.ss.usermodel.VerticalAlignment;
import org.apache.poi.ss.usermodel.Workbook;
import org.apache.poi.xssf.streaming.SXSSFSheet;
import org.apache.poi.xssf.streaming.SXSSFWorkbook;

/**
 * A class that creates, manages and writes an Excel workbook and its sheets.
 * Populates the sheets with MeasureInfo instance data.
 * Writes the workbook to a file.
 * 
 * @author Dan Donahue
 *
 */
public class WorkbookManager {

	//Output fileName
	private String EXTRACTED_MEASURES_FILENAME = "";

	private SXSSFWorkbook workbook = null;
	private Sheet fullSheet = null;
	private Sheet igSheet = null;

	// The two sheets created in the workbook have the following names:
	private static String FULL_SHEET_NAME = "Measures";
	private static String IG_SHEET_NAME = "IG Table Format";
	
	// Some static values we use often...
	private static final String  NEWLINE = "\n";  // Note...this is also defined in MeasureInfo.  It's just cleaner to have it here, also.
	private static final boolean WRAP = true;
	private static final boolean NO_WRAP = false;
	private static final int DEFAULT_CELL_WITDH = 50;
	
	// The list of CellStyleInfo objects, one per every column in the two sheets we create...
	private static  HashMap<Integer, CellStyleInfo> CELL_STYLES = new HashMap<Integer, CellStyleInfo>();
	private static  HashMap<Integer, CellStyleInfo> IG_CELL_STYLES = new HashMap<Integer, CellStyleInfo>();

	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

	// This internal class holds style objects for cells in each column of the spreadsheets.
	private static class CellStyleInfo {
		public String name = "Cell Name";   // **Note: This field is also used when populating the column names of the sheets.
		public int width = 0;               // Cell width. If width = 0, use the with of the 'name' text. If width = -1, use the default width .
		public CellStyle style;             // Wrapping, alignment, etc.
		
		public CellStyleInfo(Workbook wb, String string, int w, boolean b,  HorizontalAlignment ha, VerticalAlignment va) {
			this.name = string;
			if (w == 0 ) {
				w = string.length() + 3;  // Add 3 for padding.
			}
			this.width = w;
			style = wb.createCellStyle();
			style.setWrapText(b);
			style.setAlignment(ha);
			style.setVerticalAlignment(va);
		}
	}
	
	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
	
	// Constructor
	/**
	 * Creates a WorkbookManager instance that will write spreadsheet data to the given baseOutputFilename
	 * 
	 * @param baseOutputFilename  Filename of output spreadsheet. (The filename will have a yyyy-MM-dd_hhmmss timestamp added to it.)
	 */
	public WorkbookManager (String baseOutputFilename) {
		// Initialize everything prior to populating and writing.
		
		// Generate a new date-stamped spreadsheet each time a workbook manager is created/executed.   
		SimpleDateFormat now = new SimpleDateFormat("yyyy-MM-dd_hhmmss");
		this.EXTRACTED_MEASURES_FILENAME = baseOutputFilename + "_MeasureInfo_" + now.format(new Date()) + ".xls";
		
		// Create the actual Excel workbook with two sheets...
		this.workbook = new SXSSFWorkbook();
		this.fullSheet = workbook.createSheet(FULL_SHEET_NAME);
		this.igSheet = workbook.createSheet(IG_SHEET_NAME);

	    // Set up the styles to be used in the cells for each column
	    setCellStyles();
	    
	    // Set each sheet to enable auto-sizing
	    ((SXSSFSheet)this.fullSheet).trackAllColumnsForAutoSizing(); 
	    ((SXSSFSheet)this.igSheet).trackAllColumnsForAutoSizing(); 

	}

	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

	/**
	 * The method takes a list of MeasureInfo objects and populates an Excel spreadsheet (workbook) with the data.
	 * 
	 * @param measures the list of MeasureInfo objects 
	 */
	public void populate(ArrayList<MeasureInfo> measures) {
		// Given a list of MeasureInfo instances, populate the two sheets with that info.
		System.out.println("Populating spreadsheet with " + measures.size() + " measures:");
		// Populate the Full sheet
	    // Column names...
	    Row row = this.fullSheet.createRow(0);
	    populateColumnNames(row);
	    // Measure Data...
	    int rowNum = 1;
	    for (MeasureInfo measure : measures) {
	    	System.out.println("    Populating " + measure.getCMSName());
	    	populateRow(this.fullSheet.createRow(rowNum++), measure);
	    	
	    }
	    // Auto-size...
	    // Note: We have to do auto-sizing after all cells have been populated...but only auto-size those
	    // columns that are marked to not wrap text....
	    for (int i = 0; i < CELL_STYLES.size(); i++) {
		    if (!CELL_STYLES.get(i).style.getWrapText()) {
		    	this.fullSheet.autoSizeColumn(i);
		    }
		}
	    
	    // Populate the IG info sheet
	    // Column names...
	    Row rowIG = this.igSheet.createRow(0);
	    populateIGColumnNames(rowIG);
	    // Measure Data...
	    rowNum = 1;
	    for (MeasureInfo measure : measures) {
	    	populateIGRow(this.igSheet.createRow(rowNum++), measure);
	    }
	    // Auto-size...
	    // Note: We have to do auto-sizing after all cells have been populated...but only auto-size those
	    // columns that are marked to not wrap text....
	    for (int i = 0; i < IG_CELL_STYLES.size(); i++) {
		    if (!IG_CELL_STYLES.get(i).style.getWrapText()) {
		    	this.igSheet.autoSizeColumn(i);
		    }
		}
	}

	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

	/**
	 * This method writes the spreadsheet to the filename provided in the constructor.
	 * 
	 */
	public void write() {
		// Write the workbook to a date-stamped file.
	    System.out.println("Writing results spreasheet to file " + this.EXTRACTED_MEASURES_FILENAME);
	    try {
		    File f = new File(this.EXTRACTED_MEASURES_FILENAME);
		    if (!f.exists()) {
		        f.createNewFile();
		    }
		    FileOutputStream out = new FileOutputStream(this.EXTRACTED_MEASURES_FILENAME);
		    this.workbook.write(out);
		    out.close();
	    }
	    catch (Exception e) {
	    	System.err.println(e.getMessage());
	    }
	    //After everything is written, then we dispose the temp file.
	    this.workbook.dispose();

	}

	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

	// Private methods.
	
	// Initialization routine to create the cell styles for each column in the workbook sheets (including column names)...
	private  void setCellStyles() {
		CELL_STYLES.put(0, new CellStyleInfo(workbook, "CBE", 10, NO_WRAP,  HorizontalAlignment.LEFT, VerticalAlignment.TOP));
		CELL_STYLES.put(1, new CellStyleInfo(workbook, "CMS", 10, NO_WRAP, HorizontalAlignment.LEFT, VerticalAlignment.TOP));
		CELL_STYLES.put(2, new CellStyleInfo(workbook, "Version", 0, NO_WRAP,  HorizontalAlignment.LEFT, VerticalAlignment.TOP));
		CELL_STYLES.put(3, new CellStyleInfo(workbook, "Author", 30,WRAP,  HorizontalAlignment.LEFT, VerticalAlignment.TOP));   // QRDA-1305
		CELL_STYLES.put(4, new CellStyleInfo(workbook, "Measure Scoring", 0, NO_WRAP, HorizontalAlignment.LEFT, VerticalAlignment.TOP));
		CELL_STYLES.put(5, new CellStyleInfo(workbook, "Measure", -1, WRAP,  HorizontalAlignment.LEFT, VerticalAlignment.TOP));
		CELL_STYLES.put(6, new CellStyleInfo(workbook, "Description", -1, WRAP,  HorizontalAlignment.LEFT, VerticalAlignment.TOP));
		CELL_STYLES.put(7, new CellStyleInfo(workbook, "Version Specific ID", 40, NO_WRAP,  HorizontalAlignment.LEFT, VerticalAlignment.TOP));
		CELL_STYLES.put(8, new CellStyleInfo(workbook, "Version Neutral ID", 40, NO_WRAP,  HorizontalAlignment.LEFT, VerticalAlignment.TOP));
		CELL_STYLES.put(9, new CellStyleInfo(workbook, "Population UUIDs", 60, WRAP,  HorizontalAlignment.LEFT, VerticalAlignment.TOP));
		CELL_STYLES.put(10, new CellStyleInfo(workbook, "Measure Population ID", 40, NO_WRAP, HorizontalAlignment.LEFT, VerticalAlignment.TOP));

		IG_CELL_STYLES.put(0, new CellStyleInfo(workbook, "CBE", 10, NO_WRAP,  HorizontalAlignment.LEFT, VerticalAlignment.TOP));
		IG_CELL_STYLES.put(1, new CellStyleInfo(workbook, "eCQM CMS #", 0, NO_WRAP,  HorizontalAlignment.LEFT, VerticalAlignment.TOP));
		IG_CELL_STYLES.put(2, new CellStyleInfo(workbook, "Version Specific Measure ID", 40, NO_WRAP,  HorizontalAlignment.LEFT, VerticalAlignment.TOP));
		IG_CELL_STYLES.put(3, new CellStyleInfo(workbook, "Measure Populations", 20, WRAP,  HorizontalAlignment.LEFT, VerticalAlignment.TOP));
		IG_CELL_STYLES.put(4, new CellStyleInfo(workbook, "Measure Population UUIDs", 40, WRAP,  HorizontalAlignment.LEFT, VerticalAlignment.TOP));

		
		// Set default width for full sheet cells.
		Sheet fullSheet = this.workbook.getSheet(WorkbookManager.FULL_SHEET_NAME);
		fullSheet.setDefaultColumnWidth(DEFAULT_CELL_WITDH );

		// Set the actual width for cells, as specified in the cellStyleInfo objects...
		for (int i=0; i< CELL_STYLES.size();i++) {
			int width =  fullSheet.getDefaultColumnWidth() * 256; // Assume we'll use default, unless this cell's style has a width specified. (> -1)
			if (CELL_STYLES.get(i).width > -1) {
				width = CELL_STYLES.get(i).width *256; // IDK why we have to multiply by 256, but we do.
			}
			fullSheet.setColumnWidth(i,width);
		}
		

		// Set default width for IG sheet cells.
		Sheet igSheet = this.workbook.getSheet(WorkbookManager.IG_SHEET_NAME);
		igSheet.setDefaultColumnWidth(20);
		
		// Set the actual width for cells, as specified in the cellStyleInfo objects...
		for (int i=0; i<IG_CELL_STYLES.size();i++) {
			int width =  igSheet.getDefaultColumnWidth() * 256; // Assume we'll use default, unless this cell's style has a width specified. (> -1)
			if (IG_CELL_STYLES.get(i).width > -1) {
				width = IG_CELL_STYLES.get(i).width *256; // IDK why we have to multiply by 256, but we do.
			}
			igSheet.setColumnWidth(i,width);
		}
	}

	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

	private static void populateColumnNames(Row row) {
		// Create the column names for the full sheet
		for (int i = 0; i < CELL_STYLES.size(); i++) {
	    	Cell cell = row.createCell(i);
	    	cell.setCellValue(CELL_STYLES.get(i).name);
	    }	
	}

	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

	private static void populateIGColumnNames(Row row) {
		// Create the column names for the IG formatted sheet
		for (int i = 0; i < IG_CELL_STYLES.size(); i++) {
	    	Cell cell = row.createCell(i);
	    	cell.setCellValue(IG_CELL_STYLES.get(i).name);
	    }	
	}

	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

	private static void populateRow(Row row, MeasureInfo measure) {
		// Populate a row in the full sheet by creating a cell under each column, setting the appropriate cell style, then adding the appropriate measure data for that field

		// CBE number
		Cell cell0 = row.createCell(0);
		cell0.setCellStyle(CELL_STYLES.get(0).style);
    	cell0.setCellValue(measure.getCBE());
    	
    	// CMS ID
    	Cell cell1 = row.createCell(1);
    	cell1.setCellStyle(CELL_STYLES.get(1).style);
    	cell1.setCellValue(measure.getCMS());

    	// CMS version
       	Cell cell2 = row.createCell(2);
    	cell2.setCellStyle(CELL_STYLES.get(2).style);
    	cell2.setCellValue(measure.getVersion());

    	// Author QRDA-1305
       	Cell cell3 = row.createCell(3);
    	cell3.setCellStyle(CELL_STYLES.get(3).style);
    	cell3.setCellValue(measure.getAuthor());

    	// Scoring type (PROPR, etc)
    	Cell cell4 = row.createCell(4);
    	cell4.setCellStyle(CELL_STYLES.get(4).style);
    	cell4.setCellValue(measure.getScoring());
    	
    	// Measure Name
    	Cell cell5 = row.createCell(5);
    	cell5.setCellStyle(CELL_STYLES.get(5).style);
    	cell5.setCellValue(measure.getName());
    	
    	// Measure description
    	Cell cell6 = row.createCell(6);
    	cell6.setCellStyle(CELL_STYLES.get(6).style);
    	cell6.setCellValue(measure.getDescription());
    	
     	// Version specific UUID
    	Cell cell7 = row.createCell(7);
    	cell7.setCellStyle(CELL_STYLES.get(7).style);
    	cell7.setCellValue(measure.getVersionSpecificID());
    	
    	// Version neutral UUID
    	Cell cell8 = row.createCell(8);
    	cell8.setCellStyle(CELL_STYLES.get(8).style);
    	cell8.setCellValue(measure.getVersionNeutralID());
    	
     	// All of the population name:uuid pairs
    	Cell cell9 = row.createCell(9);
    	cell9.setCellStyle(CELL_STYLES.get(9).style);
    	cell9.setCellValue(measure.getPopulations().replaceAll(",", WorkbookManager.NEWLINE));  //Replace comma delimiter with newline delimiter.
  
    	// All of the measure observation data:  name:uuid pairs. 
       	Cell cell10 = row.createCell(10);
    	cell10.setCellStyle(CELL_STYLES.get(10).style);
    	cell10.setCellValue(measure.getMeasurePopulationID());

	}

	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

	private static void populateIGRow(Row row, MeasureInfo measure) {
		// Populate a row in the IG formatted sheet by creating a cell under each column, setting the appropriate cell style, then adding the appropriate measure data for that field

		// CBE number
		Cell cell0 = row.createCell(0);
		cell0.setCellStyle(IG_CELL_STYLES.get(0).style);
    	cell0.setCellValue(measure.getCBE());
    	
    	// CMS full name (CMSNUMvCMSVersion)
    	Cell cell1 = row.createCell(1);
    	cell1.setCellStyle(IG_CELL_STYLES.get(1).style);
    	cell1.setCellValue(measure.getCMSName());
    	
    	// Version specific UUID
    	Cell cell2 = row.createCell(2);
    	cell2.setCellStyle(IG_CELL_STYLES.get(2).style);
    	cell2.setCellValue(measure.getVersionSpecificID());
    	
    	// The population names, one per line
    	Cell cell3 = row.createCell(3);
    	cell3.setCellStyle(IG_CELL_STYLES.get(3).style);
    	cell3.setCellValue(measure.getPopNames());
    	
    	// The population uuids, one per line - corresponding line-by-line to names in  previous cell 
    	Cell cell4 = row.createCell(4);
    	cell4.setCellStyle(IG_CELL_STYLES.get(4).style);
    	cell4.setCellValue(measure.getPopIDs());
    	
	}
	
	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

}
