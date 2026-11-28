package invoicing.Helper;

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
 * User settings of the EXT module, saved under ~/.ctsinvoicing so they survive
 * between runs and JAR upgrades:
 * <ul>
 *     <li>ext-mappings.csv: saved Project Client / Project EXT / Descr EXT per project found in the data</li>
 *     <li>management.txt: people excluded from the FTE count (one name per line)</li>
 * </ul>
 */
public class ExtSettings {

    public static final List<String> DEFAULT_MANAGEMENT = List.of(
            "Achraf Saloumi",
            "Anisse Khaiar",
            "Younes Akhrif"
    );

    private static final String MAPPINGS_FILE = "ext-mappings.csv";
    private static final String MANAGEMENT_FILE = "management.txt";
    private static final String SEP = ";";
    private static final String HEADER = "Name in data;Project Client;Project EXT;Descr EXT";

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
    }

    private final Path folder;

    public ExtSettings() {
        this(Path.of(System.getProperty("user.home", "."), ".ctsinvoicing"));
    }

    public ExtSettings(Path folder) {
        this.folder = folder;
    }

    public Path getFolder() {
        return folder;
    }

    // ---------------------------------------------------------------------
    // EXT mappings
    // ---------------------------------------------------------------------

    /** Saved mappings, keyed by {@link #key(String)} of the name in the data, in file order. */
    public Map<String, ExtMapping> loadMappings() {
        Map<String, ExtMapping> result = new LinkedHashMap<>();
        Path file = folder.resolve(MAPPINGS_FILE);
        if (!Files.exists(file)) {
            return result;
        }
        try {
            List<String> lines = Files.readAllLines(file, StandardCharsets.UTF_8);
            for (int i = 0; i < lines.size(); i++) {
                String line = lines.get(i);
                if (i == 0 && line.startsWith("﻿")) {
                    line = line.substring(1);
                }
                if (line.isBlank() || (i == 0 && line.equalsIgnoreCase(HEADER))) {
                    continue;
                }
                List<String> cols = parseCsvLine(line);
                while (cols.size() < 4) cols.add("");
                ExtMapping m = new ExtMapping(cols.get(0), cols.get(1), cols.get(2), cols.get(3));
                if (!m.getSourceName().isEmpty()) {
                    result.put(key(m.getSourceName()), m);
                }
            }
        } catch (IOException e) {
            System.err.println("Unable to read " + file + ": " + e.getMessage());
        }
        return result;
    }

    public void saveMappings(Iterable<ExtMapping> mappings) throws IOException {
        Files.createDirectories(folder);
        StringBuilder sb = new StringBuilder("﻿").append(HEADER).append(System.lineSeparator());
        for (ExtMapping m : mappings) {
            if (m.getSourceName().isEmpty()) continue;
            sb.append(csv(m.getSourceName())).append(SEP)
                    .append(csv(m.getProjectClient())).append(SEP)
                    .append(csv(m.getProjectExt())).append(SEP)
                    .append(csv(m.getDescrExt())).append(System.lineSeparator());
        }
        Files.writeString(folder.resolve(MAPPINGS_FILE), sb.toString(), StandardCharsets.UTF_8);
    }

    // ---------------------------------------------------------------------
    // Management list (excluded from FTE)
    // ---------------------------------------------------------------------

    public List<String> loadManagement() {
        Path file = folder.resolve(MANAGEMENT_FILE);
        if (!Files.exists(file)) {
            return new ArrayList<>(DEFAULT_MANAGEMENT);
        }
        try {
            List<String> names = new ArrayList<>();
            for (String line : Files.readAllLines(file, StandardCharsets.UTF_8)) {
                String name = clean(line.replace("﻿", ""));
                if (!name.isEmpty() && !name.startsWith("#")) {
                    names.add(name);
                }
            }
            return names;
        } catch (IOException e) {
            System.err.println("Unable to read " + file + ": " + e.getMessage());
            return new ArrayList<>(DEFAULT_MANAGEMENT);
        }
    }

    public void saveManagement(List<String> names) throws IOException {
        Files.createDirectories(folder);
        StringBuilder sb = new StringBuilder();
        for (String n : names) {
            String name = clean(n);
            if (!name.isEmpty()) sb.append(name).append(System.lineSeparator());
        }
        Files.writeString(folder.resolve(MANAGEMENT_FILE), sb.toString(), StandardCharsets.UTF_8);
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

    private static String csv(String value) {
        String v = value == null ? "" : value;
        if (v.contains(SEP) || v.contains("\"")) {
            return "\"" + v.replace("\"", "\"\"") + "\"";
        }
        return v;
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
