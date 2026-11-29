package invoicing.Helper;

import java.io.File;
import java.io.IOException;
import java.nio.charset.StandardCharsets;
import java.nio.file.Files;
import java.nio.file.Path;
import java.text.Normalizer;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Locale;
import java.util.Map;
import java.util.TreeSet;

/**
 * Settings of the EXT module, saved in the shared Settings.xlsx workbook so everyone who pulls
 * the repository gets them:
 * <ul>
 *     <li>sheet Saved EXT: saved Project Client / Project EXT / Descr EXT per project found in the data</li>
 *     <li>sheet Management FTE: people excluded from the FTE count (one name per row)</li>
 * </ul>
 * Older versions kept them in ~/.ctsinvoicing; {@link SettingsMigration} copies those entries once.
 */
public class ExtSettings {

    public static final List<String> DEFAULT_MANAGEMENT = List.of(
            "Achraf Saloumi",
            "Anisse Khaiar",
            "Younes Akhrif"
    );

    public static final List<String> MAPPING_HEADER = List.of("Name in data", "Project Client", "Project EXT", "Descr EXT");
    public static final List<String> MANAGEMENT_HEADER = List.of("Name");

    static final String LEGACY_MAPPINGS_FILE = "ext-mappings.csv";
    static final String LEGACY_MANAGEMENT_FILE = "management.txt";
    private static final String SEP = ";";
    private static final String LEGACY_HEADER = String.join(SEP, MAPPING_HEADER);

    /** One saved EXT mapping. The key is the project name as it appears in the data. */
    public static class ExtMapping {
        private final String sourceName;
        private String projectClient;
        private String projectExt;
        private String descrExt;

        public ExtMapping(String sourceName, String projectClient, String projectExt, String descrExt) {
            this.sourceName = clean(sourceName);
            this.projectClient = clean(projectClient);
            this.projectExt = clean(projectExt);
            this.descrExt = clean(descrExt);
        }

        public String getSourceName() { return sourceName; }
        public String getProjectClient() { return projectClient; }
        public String getProjectExt() { return projectExt; }
        public String getDescrExt() { return descrExt; }

        public void setProjectClient(String projectClient) { this.projectClient = clean(projectClient); }
        public void setProjectExt(String projectExt) { this.projectExt = clean(projectExt); }
        public void setDescrExt(String descrExt) { this.descrExt = clean(descrExt); }

        /** A mapping is complete when it has a real EXT code and a description. */
        public boolean isComplete() {
            return !projectExt.isEmpty() && !"Pending".equalsIgnoreCase(projectExt) && !descrExt.isEmpty();
        }

        List<String> toRow() {
            return List.of(sourceName, projectClient, projectExt, descrExt);
        }
    }

    /** Where the settings are saved, for messages. */
    public File getLocation() {
        return SettingsFile.editableFile();
    }

    // ---------------------------------------------------------------------
    // EXT mappings
    // ---------------------------------------------------------------------

    /** Saved mappings, keyed by {@link #key(String)} of the name in the data, in sheet order. */
    public Map<String, ExtMapping> loadMappings() {
        List<List<String>> rows = SettingsFile.readRows(SettingsFile.SAVED_EXT_SHEET);
        return rows == null ? new LinkedHashMap<>() : mappingsFromRows(rows);
    }

    static Map<String, ExtMapping> mappingsFromRows(List<List<String>> rows) {
        Map<String, ExtMapping> result = new LinkedHashMap<>();
        for (List<String> row : rows) {
            List<String> cols = new ArrayList<>(row);
            while (cols.size() < 4) cols.add("");
            ExtMapping m = new ExtMapping(cols.get(0), cols.get(1), cols.get(2), cols.get(3));
            if (!m.getSourceName().isEmpty()) {
                result.put(key(m.getSourceName()), m);
            }
        }
        return result;
    }

    public void saveMappings(Iterable<ExtMapping> mappings) throws IOException {
        List<List<String>> rows = mappingRows(mappings);
        SettingsFile.update(wb -> SettingsFile.writeRows(wb, SettingsFile.SAVED_EXT_SHEET, MAPPING_HEADER, rows));
    }

    static List<List<String>> mappingRows(Iterable<ExtMapping> mappings) {
        List<List<String>> rows = new ArrayList<>();
        for (ExtMapping m : mappings) {
            if (!m.getSourceName().isEmpty()) rows.add(m.toRow());
        }
        return rows;
    }

    /** Mappings of the former ~/.ctsinvoicing/ext-mappings.csv. */
    static Map<String, ExtMapping> readLegacyMappings(Path file) throws IOException {
        Map<String, ExtMapping> result = new LinkedHashMap<>();
        List<String> lines = Files.readAllLines(file, StandardCharsets.UTF_8);
        for (int i = 0; i < lines.size(); i++) {
            String line = lines.get(i).replace("\uFEFF", "");
            if (line.isBlank() || (i == 0 && line.equalsIgnoreCase(LEGACY_HEADER))) {
                continue;
            }
            List<String> cols = parseCsvLine(line);
            while (cols.size() < 4) cols.add("");
            ExtMapping m = new ExtMapping(cols.get(0), cols.get(1), cols.get(2), cols.get(3));
            if (!m.getSourceName().isEmpty()) {
                result.put(key(m.getSourceName()), m);
            }
        }
        return result;
    }

    // ---------------------------------------------------------------------
    // Management list (excluded from FTE)
    // ---------------------------------------------------------------------

    public List<String> loadManagement() {
        List<List<String>> rows = SettingsFile.readRows(SettingsFile.MANAGEMENT_SHEET);
        if (rows == null) {
            return new ArrayList<>(DEFAULT_MANAGEMENT);
        }
        List<String> names = new ArrayList<>();
        for (List<String> row : rows) {
            String name = row.isEmpty() ? "" : clean(row.get(0));
            if (!name.isEmpty()) names.add(name);
        }
        return names;
    }

    public void saveManagement(List<String> names) throws IOException {
        List<List<String>> rows = managementRows(names);
        SettingsFile.update(wb -> SettingsFile.writeRows(wb, SettingsFile.MANAGEMENT_SHEET, MANAGEMENT_HEADER, rows));
    }

    static List<List<String>> managementRows(List<String> names) {
        List<List<String>> rows = new ArrayList<>();
        for (String n : names) {
            String name = clean(n);
            if (!name.isEmpty()) rows.add(List.of(name));
        }
        return rows;
    }

    /** Names of the former ~/.ctsinvoicing/management.txt. */
    static List<String> readLegacyManagement(Path file) throws IOException {
        List<String> names = new ArrayList<>();
        for (String line : Files.readAllLines(file, StandardCharsets.UTF_8)) {
            String name = clean(line.replace("\uFEFF", ""));
            if (!name.isEmpty() && !name.startsWith("#")) {
                names.add(name);
            }
        }
        return names;
    }

    /**
     * Normalizes a person name so "Achraf Saloumi", "SALOUMI ACHRAF" and "Saloumi, Achraf"
     * all give the same value: accents and punctuation removed, words sorted.
     */
    public static String personKey(String name) {
        if (name == null) return "";
        String n = Normalizer.normalize(name, Normalizer.Form.NFD)
                .replaceAll("\\p{M}+", "")
                .toLowerCase(Locale.ROOT)
                .replaceAll("[^a-z0-9]+", " ")
                .trim();
        if (n.isEmpty()) return "";
        return String.join(" ", new TreeSet<>(Arrays.asList(n.split(" "))));
    }

    /** Case and spacing insensitive key for a project name. */
    public static String key(String projectName) {
        if (projectName == null) return "";
        return Normalizer.normalize(projectName, Normalizer.Form.NFD)
                .replaceAll("\\p{M}+", "")
                .toLowerCase(Locale.ROOT)
                .replaceAll("\\s+", " ")
                .trim();
    }

    // ---------------------------------------------------------------------
    // CSV helpers
    // ---------------------------------------------------------------------

    private static String clean(String s) {
        return s == null ? "" : s.replace('\n', ' ').replace('\r', ' ').trim();
    }

    static List<String> parseCsvLine(String line) {
        List<String> cols = new ArrayList<>();
        StringBuilder cur = new StringBuilder();
        boolean inQuotes = false;
        for (int i = 0; i < line.length(); i++) {
            char c = line.charAt(i);
            if (inQuotes) {
                if (c == '"') {
                    if (i + 1 < line.length() && line.charAt(i + 1) == '"') {
                        cur.append('"');
                        i++;
                    } else {
                        inQuotes = false;
                    }
                } else {
                    cur.append(c);
                }
            } else if (c == '"') {
                inQuotes = true;
            } else if (c == SEP.charAt(0)) {
                cols.add(cur.toString());
                cur.setLength(0);
            } else {
                cur.append(c);
            }
        }
        cols.add(cur.toString());
        return cols;
    }
}
