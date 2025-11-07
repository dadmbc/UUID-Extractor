package com.icf.extractor;

import java.sql.PseudoColumnUsage;

/*
 * New file for one-step version of the program.
 * 
 * Holds the measure information gathered from each measure xml file.
 * 
 * QRDA-1099
 * QRDA-1190  				05-23-2022
 * QRDA-1191  				05-23-2022
 * QRDA-1192  				05-23-2022
 * QRDA-1437,  QRDA-1466  	01-14-2025 - Handle MSROBS entries
 */

import java.util.HashMap;

/**
 * This class collects all of the info gleaned from a measure xml file, including possible multiple population sets.
 * This class contains methods to format the measure data into strings that are written to a generated Excel spreadsheet.
 * 
 * @author Dan Donahue
 *
 */
public class MeasureInfo {
	
	private static final String NEWLINE = "\n";
	private static final String INDENT = "   "; // QRDA-1305
	
	// QRDA-1192 No longer need a hashmap for population id codes (IPOP, NUMER, etc), as we get those from the xml file now.

	// QRDA-1190, QRDA-1191 Hashmap to map from "measure xml 'measure observation' criteria reference types" to excel sheet column value suffixes in generated xsl file
	private static HashMap<String, String> OBSERVATION_TYPES;
	static {
		OBSERVATION_TYPES = new HashMap<String,String>();
		OBSERVATION_TYPES.put("numerator", "NUMER");
		OBSERVATION_TYPES.put("denominator", "DENOM");
		OBSERVATION_TYPES.put("measurePopulation", "MSRPOP");
		OBSERVATION_TYPES.put("measureObservation", "MSROBS");  // QRDA-1437 new additions to handle measure observations
	}
	
	private Integer numPopulations = 1;  // QRDA-1305 How many population sets does this measure have.  1..*
	
		
	// The actual data elements we get for each measure....
	private String CBE = "";
	private String CMS = "";
	private String name = "";
	private String author = "";
	private String description = "";
	private String scoring = "PROPOR";
	private String version = "";
	private String versionSpecificID = "";
	private String versionNeutralID ="";
	private String measurePopulationID = "";
	private String populations = ""; // a comma delimited list of name:uuid pairs, e.g.  IPOP:uuid,NUMER 1:uuid...  QRDA-1305
	
	private HashMap<Integer,PopulationSet> populationSets = new HashMap<Integer,PopulationSet>();
	
	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
	
	// Constructor (QRDA-1305)
	
	/**
	 * Creates an instance of MeasureInfo.  The constructor auto-creates an initial PopulationSet.
	 */
	public MeasureInfo () {
			addPopulationSet(numPopulations);
	}

	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

	// Getters
	public String getCBE() {
		return this.CBE;
	}
	public String getCMS() {
		return this.CMS;
	}
	public String getName() {
		return this.name;
	}
	public String getAuthor() { // QRDA-1305
		return this.author;
	}
	public String getDescription() {
		return this.description;
	}
	public String getScoring() {
		return this.scoring;
	}
	public String getVersion() {
		return this.version;
	}
	public String getVersionSpecificID() {
		return this.versionSpecificID;
	}
	public String getVersionNeutralID() {
		return this.versionNeutralID;
	}
	public String getMeasurePopulationID() {
		return this.measurePopulationID;
	}
	public String getPopulations() {
		return this.populations;
	}

	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

	// Setters
	public void setCBE(String val) {
		this.CBE = val.trim();
	}
	public void setCMS(String val) {
		this.CMS = val.trim();
	}
	public void setName(String val) {
		this.name = val.trim();
	}
	public void setAuthor(String val) {  // QRDA-1305
		this.author = val.trim();
	}
	public void setDescription(String val) {
		this.description = val.trim();
	}
	public void setScoring(String val) {
		this.scoring = val.trim();
	}
	public void setVersion(String val) {
		this.version = val.trim();
	}
	public void setVersionSpecificID(String val) {
		this.versionSpecificID = val.trim();
	}
	public void setVersionNeutralID(String val) {
		this.versionNeutralID = val.trim();
	}
	public void setMeasurePopulationID(String val) {
		this.measurePopulationID = val.trim();
	}

	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
    // QRDA-1305 New functionality for getting measure author.
	/**
	 * Sets the author field to the given val. If the field is already set, then appends  the given val to the existing string, separated by a comma and newline.
	 * 
	 * @param val the author name
	 */
	public void addAuthor(String val) {
		if (val != null && !val.trim().isEmpty()) {
			val = val.trim();
			if (this.author.isEmpty()) {
				this.author = " " + val;
			}
			else {
				this.author = String.format("%s%s%S%s", author,",",NEWLINE,val);
			}
		}
	}

	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

	/**
	 * When a uuid for a population is gleaned from a measure xml file, this gets called.
	 * It formats the population name and uuid in very specific ways, and adds that name and uuid pair to 
	 * the MeasureInfo's nth population set (as dictated by the num value).
	 * 
	 * @param code, for example:  IPOP
	 * @param num the nth population set for this measure
	 * @param uuid the uuid of the population
	 * @param stratumNum - a population may have multiple strata
	 */
	public void addPopulation(String code, String num, String uuid, int stratumNum) {
		Integer popSetNum = Integer.parseInt(num);
		PopulationSet ps = this.populationSets.get(popSetNum);
		if (ps == null) {
			//System.out.println(PopulationSet.INDENT + "No population set found for n=" + popSetNum );
			ps = this.addPopulationSet(popSetNum);
			numPopulations++;
		}
		// QRDA-1305 Moved formatting code to the new populationSet class.
		
		// For non-stratifiers, the generated string is <PopulationName><Counter num>:UUID, with special cases for the first population set...
		if (stratumNum <= -1) {  // Not a stratifier UUID
			ps.addUUID(code, uuid);
		}
		// For stratifier populations, the generated format is <STRAT><Strat num>-<Pop num>:UUID  with special cases for the first population set...
		else {
			ps.addStratUUID(stratumNum, uuid);
			
		}
	}

	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

	/**
	 * Once all of the population data has been gleaned from a measure.xml file, the method is called
	 * to format the data so it is suitable for output to an Excel spreadsheet.
	 * 
	 * It collects the population UUIDs from the object's populationSets into a string of name:uuid pairs. 
	 * It then appends the measure observation UUIDs to this population UUID string.
	 * (Note: the measure observation UUIDs are collected using a different process than the population IDs. 
	 * The measure observation name:uuids pairs are collected as a comma-delimited string as the measure xml file is processed.)
	 * 
	 *  @see addMeasureObservation
	 */
	public void generatePopulationData() {
		// The populations variable will/should already be populated with measure observation name:uuid pairs.
		// So create a temp string for the main populations string...
		String popString = "";
		for (Integer i = 0; i<populationSets.size(); i++) {
			PopulationSet ps = this.populationSets.get(i+1);
			if (ps == null) {
				break;
			}
			popString += ps.getPopulationsString(this.numPopulations);
			System.out.println("**** Set " + i+1 + " PopString: " + popString);
		}
		// Now set the populations string to the main populations string we just created, followed by whatever was present already in the populations string...
		this.populations = popString + populations;
	}
	
	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
	
	/**
	 * Takes a measure observation type (e.g. DENOM), the UUID for that observation, and a number indicating the nth observation of that type.
	 * Creates a string of format:   MSROBS definitionNum type: uud.   
	 * For example:  MSROBS 1 DENOM: fb8caab1-dc9e-4a95-b14f-4f5dee7c6587
	 * 
	 * @param observationType, for example DENOM
	 * @param uuid the uuid of the population
	 * @param definitionNum the nth definition of this observationType in the measure
	 */
	// QRDA-1190, QRDA-1191  Add a measure observation uuid, similar to addPopulation
	public void addMeasureObservation(String observationType, String uuid, int definitionNum) {
		String popName = "MSROBS"; 
		String obType = OBSERVATION_TYPES.get(observationType);
		populations += String.format("%s %d %s: %s,", popName, definitionNum, obType, uuid);  // MSROBS 1 DENOM:  <uuid>
	}

	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

	/**
	 * Returns the CMS name to be written to the Excel spreadsheet.
	 * For example  CMS117v6
	 * 
	 * @return CMS name and version 
	 */
	public String getCMSName() {
		// For example,  returns   CMS159v10,  or CMS11v2, etc.
		return String.format("CMS%sv%s", getCMS(), getVersion());
	}

	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

	/**
	 * Returns a newline separated string of population names in this object. 
	 * 
	 * @return  Population names ordered by populationSet, separated by NEWLINES
	 */
	public String getPopNames() {
		// populations is a comma-delimited list of name:uuid pairs. This method collects names into a \n delimited list
		String names = "";
		String[] pops = populations.split(",");
		for (String pop : pops) {
			String[] tokens = pop.split(":");
			String popName = tokens[0].trim();
			// We want to add  newline between major population sets (which begin with an IPOP entry.)
			if (popName.startsWith("IPOP") && popName.length() > 4  && !popName.endsWith("1")) {
				popName = MeasureInfo.NEWLINE + popName;
			}
			names += popName + ":" + MeasureInfo.NEWLINE;
		}
		return names;
	}

	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

	/**
	 * Returns a newline separated string of population UUIDs in this object.
	 * Each line in the string is a 1-1 correspondence to the lines in the string returned by getPopNames.
	 *  
	 * @return Population UUIDs ordered by populationSet, separated by NEWLINES.
	 */
	public String getPopIDs() {
		// populations is a comma-delimited list of name:uuid pairs. This method collects uuids into a \n delimited list
		String ids = "";
		String[] pops = this.populations.split(",");
		for (String pop : pops) {
			String[] tokens = pop.split(":");
			if (tokens.length != 2) {
				System.err.println(INDENT + "-- Error in parsing poulation ids: '" + pop + "' is not of the form name:uuid");
				continue;
			}
			String popName = tokens[0].trim();
			String uuid = tokens[1].trim();
			// We want to add  newline between major population sets (which begin with an IPOP entry.)
			if (popName.startsWith("IPOP") && popName.length() > 4  && !popName.endsWith("1")) {
				uuid = MeasureInfo.NEWLINE + uuid;
			}
			ids += uuid + MeasureInfo.NEWLINE;
		}
		return ids;
	}
	
	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
    
	// QRDA-1305 Creates a new instance of PopulationSet, with the given nth value as its population number.
	private PopulationSet addPopulationSet(Integer nth) {
		this.populationSets.put(nth, new PopulationSet(nth));
		this.numPopulations = nth;
		return this.populationSets.get(nth);
	}

	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

	// QRDA-1437,  QRDA-1466 new
	/**
	 * Returns the population set that contains the given UUID
	 * @param uuid the UUID to look for
	 * @return the population set (1-based) that contains the UUID. -1 if not found. 
	 */
	public int getPopulationSetNumContainingUUID(String uuid) {
		int num = -1;
		for (int i=0; i < populationSets.size(); i++) {
			PopulationSet ps = populationSets.get(i+1);
		    if (ps != null && ps.containsUUID(uuid)) {
		    	num = i+1;
		    	break;
		    }
		}
		return num;
	}
}
