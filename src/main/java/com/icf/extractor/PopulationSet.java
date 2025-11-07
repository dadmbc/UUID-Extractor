package com.icf.extractor;

// 01-20-2023 QRDA-1305  New class to facilitate outputting UUIDs in a pre-set order. 
// 03-20-2023 QRDA-1190, QRDA-1316 Changed order of populations in the ORDER array.
// 01-14-2025 QRDA-1437  QRDA-1466, Handle various MSROBS entries (for IPOP, DENOM and NUMER populations)

import java.util.HashMap;
import java.util.Map;
import java.util.UUID;

/**
 * A measure may have several populations, each with an associated set of population UUIDS (IPOP, NUMER, DENOM, etc.)
 * For each population in a measure, a PopulationSet object is created to hold the associated UUIDS.
 * When the collected measure data is written to the generated Excel spreasheet, a method on this class creates an
 * output string formatted so that the population UUIDs are written is a specifc order, as specified by the static ORDER variable.
 * 
 * @author Dan Donahue
 *
 */
public class PopulationSet {
	
	/**
	 * The list of population IDs used to control the order in which the population UUIDs are output to an Excel spreasheet.
	 * The order is "IPOP", "DENOM", "DENEX", "NUMER", "NUMEX", "DENEXCEP", "NUMEXCEP", "STRAT", "MSROBS", "MSRPOPL", "MSRPOPLEX"
	 */
	// QRDA-1316 - Changed order to move msrpopl and msrpoplex up to after ipop.
	// QRDA-1437,  QRDA-1466 - Changed order to put various msrobs types in their proper place
	public static final String[] ORDER = {"IPOP", "MSRPOPL", "MSRPOPLEX", "MSROBS", "MSROBS IPOP", "DENOM", "DENEX", "MSROBS DENOM", "NUMER", "NUMEX", "MSROBS NUMER", "DENEXCEP", "NUMEXCEP", "STRAT"};  // output this population set's UUIDS in this order.

	/**
	 * A fixed whitespace value used for formatting System.out messages.
	 */
	public static final String INDENT = "           ";
	
	private Integer popNum = 1; // Which population set is  this?  1, 2, 3, etc.   
	private String uUIDString = null; // What is the uuid of this set? (i.e initial population UUID)
	private HashMap<String, String> pops = new HashMap<String,String>();     // e.g.  "IPOP",uuid,  "NUMER",uuid, etc...
	private HashMap<Integer,String> strats = new HashMap<Integer,String>();  // e.g.   1,uuid   2,uuid,  etc.   for Stratifier uuids
	
	private String populationsString= "";  // A comma-separated string of name:uuid pairs, listed in the order defined in the 'order' static array.

	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

	// Constructor
	/**
	 * Creates a PopulationSet instance, with the popNum set to the given num.
	 * 
	 * @param num the nth population set of a measure
	 */
	public PopulationSet (Integer num) {
		this.popNum = num;
		System.out.println(INDENT + "Creating Population set " + num);
	}
	
	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
	
	/**
	 * Adds a population UUID to the set's pops hash map, with the population name as the key, and the UUID as the value.
	 * 
	 * @param name for example IPOP
	 * @param uuid the uuid of this population
	 */
	public void addUUID(String name, String uuid) {
		System.out.println(INDENT + "   Adding " + name + " " + uuid + " to population set " + this.popNum);
		this.pops.put(name, uuid);
	}
	
	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------
	
	/**
	 * Similar to addUUID, this methods adds a stratification population UUID to the set's strats hash map.
	 * 
	 * @param nth the nth stratifier
	 * @param uuid the uuid of this stratifier
	 */
	public void addStratUUID(Integer nth, String uuid) {
		System.out.println(INDENT + "   Adding stratifier " + nth + " " + uuid + " to population set " + this.popNum);
		this.strats.put(nth, uuid);
	}
	
	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

	/**
	 * This is, essentially, a toString() method. It creates a string containing all the population UUIDs written as name:value pairs (including stratifier UUUIDs) 
	 * presented in the order specified by the set's static ORDER variable. 
	 * 
	 * @param numSets the number of population sets in this measure. (Provided by the calling method in MeasureInfo)
	 * @return a string of comma-delimited name:value pairs 
	 */
	public String getPopulationsString(Integer numSets) {
		// If we haven't formatted the populations string yet, do so now...
		if (this.populationsString.isEmpty()) {
			setOutput(numSets);
		}
		return this.populationsString;
	}
	
	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

	private void setOutput(Integer numSets) {
		// If numSets = 1, then there is only one set of population ids, so we output the names differently.
		StringBuffer output = new StringBuffer();  // Will end up being a comma-separated list of name:uuid pairs.
		for (String key : ORDER) {
			// Stratifiers have their own formatting rule...plus there may be more than one STRAT in a population set.
			if ("STRAT".equalsIgnoreCase(key)) {
				// For each stratifier, create a name:uuid pair, where name is properly formatted per stratifier naming rules.
				StringBuffer stratOutput = new StringBuffer(); // a comma-separated list of name:uuid pairs
				for (Integer i = 1; i < 100; i++) {
					String stratID = "";
					String sUUID = this.strats.get(i);  // Get the nth stratifier
					// If there is no nth stratifier, then we've reached the end of the stratifier list...so add the stratifier name pairs we've just created to the overall output....
					if (sUUID == null) {
						output.append(stratOutput);
						break;
					} else {
						// Otherwise, create the name:uuid pair, where name is formatted according to stratifier naming rules...
						if (numSets == 1) {
							// numSets = 1, so there's only one population. Therefore, we don't add the population number (i) to the key.
							stratID = key;
						}
						else {
							stratID = key + " " + this.popNum;
						}
					    stratID = String.format("%s-%s",stratID, i);  // QRDA-1192 swapped order of args to be <Pop num>-<Strat num>
						stratOutput.append(String.format("%s:%s,", stratID, sUUID));
					}
				}
			}
			// Not dealing with stratifier output, so generate a name:uuid pair for a 'normal' population id...
			else {
				String res = this.pops.get(key);
				if (res != null) {
					output.append(String.format("%s%s:%s,", key, (numSets > 1) ? this.popNum : "", res)); // If there's only on populationSet (i.e. numSets = 1), then don't append the population set number to the name.
				}
			}
		}
		this.populationsString = output.toString();
		System.out.println(INDENT + "Population set " + this.popNum + " aggregated name:UUID string:\n" + INDENT +  "   " + this.populationsString + "\n\n");
	}

	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

	// QRDA-1437,  QRDA-1466 New
	/**
	 * Returns true if the given UUID exists in any of the populations.
	 * @param uuid the UUID to look for
	 * @return true if UUID exists in populations
	 */
    public boolean containsUUID(String uuid) {
    	boolean containsUUID = false;
        for (Map.Entry<String, String> entry : this.pops.entrySet()) {
        	System.out.println("**** Does " + uuid + " equal " + entry.getValue());
            if (uuid.equals(entry.getValue())) {
            	containsUUID = true;
                break;
            }
        }
        return containsUUID;
    }
    
	//-----------------------------------------------------------------------------------------------------------------------------------------------------------------------------------------

}
