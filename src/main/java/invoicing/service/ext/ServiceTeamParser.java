package invoicing.service.ext;


import java.util.*;

import invoicing.entities.ServiceTeam;
import invoicing.Helper.EmployeeProjectReferenceData;
import invoicing.Helper.ServiceTeamMaps;

public class ServiceTeamParser {
    private final EmployeeProjectReferenceData referenceData;

    public ServiceTeamParser() {
        try {
            referenceData = EmployeeProjectReferenceData.load();
        } catch (Exception e) {
            throw new IllegalStateException("Unable to load employee/project reference data", e);
        }
    }

    public List<ServiceTeam> parse(List<String> rawItems) {
        List<ServiceTeam> list = new ArrayList<>();
        for (String b : rawItems) {
            ServiceTeam st = parseOne(b);
            if (st != null) list.add(st);
        }
        return list;
    }

    /** Parses one service team label, or returns null when no project name can be found. */
    public ServiceTeam parseOne(String b) {
        ServiceTeam st = new ServiceTeam();
        String t[] = b.split(" > ");
        String s = t.length>1 ? t[1] : t.length == 1 ? t[0] : "";
        String bu = extractBU(s);
        String ext = extractEXT(s);
        String projectName = extractProjectName(s, bu, ext);

        st.setBu(bu);
        st.setProjectName(projectName);
        st.setExtCode(ext);
        st.setBuDescription(ServiceTeamMaps.BU_DESCRIPTION_MAP.getOrDefault(bu, ""));
        st.setSourceName(projectName);
        String description = referenceData.findProjectDescription(ext);
        if ("Pending".equals(ext) || description.isEmpty()) {
            String[] known = referenceData.findExtByProjectName(projectName);
            if (known != null && ("Pending".equals(ext) || known[0].equalsIgnoreCase(ext.replace('_', '-')))) {
                ext = "Pending".equals(ext) ? known[0] : ext;
                st.setExtCode(ext);
                description = known[1];
            }
        }
        st.setProjectDescription(description);
        return projectName.isEmpty() ? null : st;
    }

    private String extractBU(String s) {
        for (String key : ServiceTeamMaps.BU_DESCRIPTION_MAP.keySet()) {
            if (s.startsWith(key)) return key;
        }
        return "";
    }

    private String extractEXT(String s) {
        int idx = s.indexOf("EXT");
        if (idx != -1) return s.substring(idx).trim();
        // Also check for INT codes
        idx = s.indexOf("INT");
        if (idx != -1) return s.substring(idx).trim();
        // Also check for INS codes
        idx = s.indexOf("INS");
        if (idx != -1) return s.substring(idx).trim();
        return "Pending";
    }

    private String extractProjectName(String s, String bu, String ext) {
        int start = bu.isEmpty() ? 0 : s.indexOf(bu) + bu.length() + 1;
        int end = ext.equals("Pending") ? s.length() : s.indexOf(ext) - 1;
        if (start < 0 || end < 0 || start >= end) return "";
        String str = s.substring(start, end).trim();
        str = str.replaceAll("^_+|_+$", "").replace('_', ' ');
        return str;
    }
}
