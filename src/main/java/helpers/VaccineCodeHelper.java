package helpers;

import java.util.Collections;
import java.util.Map;
import java.util.TreeMap;

public final class VaccineCodeHelper {
    private static final Map<String, String> DEMO_VACCINE_CODES = createDemoVaccineCodes();
    private static final Map<String, String> PRODUCTION_VACCINE_CODES = createProductionVaccineCodes();

    private VaccineCodeHelper() {
    }

    public static String getDemoVaccineCode(String vaccineName) {
        return lookupVaccineCode(DEMO_VACCINE_CODES, vaccineName);
    }

    public static String getProductionVaccineCode(String vaccineName) {
        return lookupVaccineCode(PRODUCTION_VACCINE_CODES, vaccineName);
    }

    private static String lookupVaccineCode(Map<String, String> vaccineCodes, String vaccineName) {
        return vaccineName == null ? null : vaccineCodes.get(vaccineName.trim());
    }

    private static Map<String, String> createDemoVaccineCodes() {
        Map<String, String> vaccineCodes = new TreeMap<>(String.CASE_INSENSITIVE_ORDER);
        vaccineCodes.put("Feline Panleukopenia", "26569");
        vaccineCodes.put("Rabies", "26574");
        vaccineCodes.put("Rhino Trachitis/Feline Calicivirus", "26571");
        return Collections.unmodifiableMap(vaccineCodes);
    }

    private static Map<String, String> createProductionVaccineCodes() {
        Map<String, String> vaccineCodes = new TreeMap<>(String.CASE_INSENSITIVE_ORDER);
        vaccineCodes.put("Bordatella", "1592");
        vaccineCodes.put("Distemper 4 Way", "1744");
        vaccineCodes.put("Distemper Standalone", "1594");
        vaccineCodes.put("Feline Leukemia", "1741");
        vaccineCodes.put("Feline Leukemia Booster", "1742");
        vaccineCodes.put("FIP", "2824");
        vaccineCodes.put("FIV", "2311");
        vaccineCodes.put("Giardia", "1598");
        vaccineCodes.put("Rabies & RCP (1 year) - combo vax", "3642");
        vaccineCodes.put("Rabies - 1 year", "1740");
        vaccineCodes.put("Rabies - 3 year", "1599");
        vaccineCodes.put("RCP - 1 year", "1743");
        vaccineCodes.put("RCP - 3 year", "1918");
        vaccineCodes.put("RCP - adult initial", "5163");
        vaccineCodes.put("RCP - kitten A", "2397");
        vaccineCodes.put("RCP - kitten B", "1932");
        vaccineCodes.put("RCP - kitten C", "2689");
        vaccineCodes.put("RCP intranasal adult", "1746");
        vaccineCodes.put("RCP intranasal kitten", "2825");
        return Collections.unmodifiableMap(vaccineCodes);
    }
}
