package invoicing.service.ext;

import invoicing.Helper.ExtSettings;
import invoicing.Helper.ExtSettings.ExtMapping;
import invoicing.entities.ServiceTeam;

import java.util.ArrayList;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.function.Consumer;

/**
 * Applies the saved Project Client / Project EXT / Descr EXT mappings to the parsed projects,
 * saves the new complete ones and asks the user for the missing ones.
 */
public class ExtMappingResolver {
    private final ExtSettings settings;

    public ExtMappingResolver(ExtSettings settings) {
        this.settings = settings;
    }

    public void resolve(List<ServiceTeam> items, ExtMappingPrompt prompt, Consumer<String> log) {
        Map<String, ExtMapping> saved = settings.loadMappings();
        boolean changed = false;

        // Projects seen in this run without a saved mapping, one entry per project.
        Map<String, ExtMapping> unsaved = new LinkedHashMap<>();
        for (ServiceTeam st : items) {
            String key = ExtSettings.key(st.getSourceName());
            if (key.isEmpty() || saved.containsKey(key) || unsaved.containsKey(key)) {
                continue;
            }
            unsaved.put(key, new ExtMapping(st.getSourceName(), st.getProjectName(), st.getExtCode(), st.getProjectDescription()));
        }

        List<ExtMapping> missing = new ArrayList<>();
        for (Map.Entry<String, ExtMapping> e : unsaved.entrySet()) {
            if (e.getValue().isComplete()) {
                saved.put(e.getKey(), e.getValue());
                changed = true;
            } else {
                missing.add(e.getValue());
            }
        }

        if (!missing.isEmpty() && prompt != null) {
            log.accept("  - ExtCode Info: " + missing.size() + " project(s) without a saved EXT, asking for them.");
            if (prompt.askMissing(missing)) {
                for (ExtMapping m : missing) {
                    if (!m.getProjectExt().isEmpty() && !"Pending".equalsIgnoreCase(m.getProjectExt())) {
                        if (m.getProjectClient().isEmpty()) {
                            m.setProjectClient(m.getSourceName());
                        }
                        saved.put(ExtSettings.key(m.getSourceName()), m);
                        changed = true;
                    }
                }
            } else {
                log.accept("  - ExtCode Info: EXT dialog cancelled, those projects stay Pending.");
            }
        }

        if (changed) {
            try {
                settings.saveMappings(saved.values());
                log.accept("  - ExtCode Info: EXT mappings saved in " + settings.getLocation());
            } catch (Exception e) {
                log.accept("  ! ExtCode Warning: unable to save EXT mappings: " + e.getMessage());
            }
        }

        for (ServiceTeam st : items) {
            ExtMapping m = saved.get(ExtSettings.key(st.getSourceName()));
            if (m == null) {
                continue;
            }
            String labelExt = st.getExtCode();
            if (labelExt != null && !"Pending".equalsIgnoreCase(labelExt) && !m.getProjectExt().isEmpty()
                    && !normalizeExt(labelExt).equals(normalizeExt(m.getProjectExt()))) {
                log.accept("  - ExtCode Info: " + st.getSourceName() + " has " + labelExt
                        + " in the data but " + m.getProjectExt() + " is saved; using the saved one.");
            }
            if (!m.getProjectClient().isEmpty()) st.setProjectName(m.getProjectClient());
            if (!m.getProjectExt().isEmpty()) st.setExtCode(m.getProjectExt());
            st.setProjectDescription(m.getDescrExt());
        }
    }

    private static String normalizeExt(String ext) {
        return ext.trim().replace('_', '-').toUpperCase(java.util.Locale.ROOT);
    }
}
