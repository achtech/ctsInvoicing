package invoicing.Helper;

import java.io.IOException;
import java.nio.file.Files;
import java.nio.file.Path;
import java.nio.file.StandardCopyOption;
import java.util.ArrayList;
import java.util.HashSet;
import java.util.LinkedHashMap;
import java.util.List;
import java.util.Map;
import java.util.Set;
import java.util.function.Consumer;

/**
 * Copies, once, the settings that older versions saved in ~/.ctsinvoicing into the shared Settings.xlsx:
 * ext-mappings.csv into Saved EXT, management.txt into Management FTE and bank-holidays.txt into Bank Holidays.
 * <p>
 * Entries already in the workbook are kept; only the missing ones are added. Each migrated file is then
 * renamed to *.migrated so it isn't copied again. When the workbook can't be saved (open in Excel, for
 * example) nothing is renamed and the copy is tried again at the next start.
 */
public final class SettingsMigration {

    private SettingsMigration() {
    }

    public static Path legacyFolder() {
        return Path.of(System.getProperty("user.home", "."), ".ctsinvoicing");
    }

    public static void migrate(Consumer<String> log) {
        migrate(legacyFolder(), log);
    }

    static void migrate(Path folder, Consumer<String> log) {
        Path mappingsFile = folder.resolve(ExtSettings.LEGACY_MAPPINGS_FILE);
        Path managementFile = folder.resolve(ExtSettings.LEGACY_MANAGEMENT_FILE);
        Path holidaysFile = folder.resolve(BankHolidays.LEGACY_FILE_NAME);
        if (!Files.isRegularFile(mappingsFile) && !Files.isRegularFile(managementFile) && !Files.isRegularFile(holidaysFile)) {
            return;
        }

        List<Path> migrated = new ArrayList<>();
        List<String> summary = new ArrayList<>();
        try {
            SettingsFile.update(wb -> {
                if (Files.isRegularFile(mappingsFile)) {
                    Map<String, ExtSettings.ExtMapping> merged = new LinkedHashMap<>();
                    org.apache.poi.ss.usermodel.Sheet sheet = wb.getSheet(SettingsFile.SAVED_EXT_SHEET);
                    if (sheet != null) {
                        merged.putAll(ExtSettings.mappingsFromRows(SettingsFile.readSheet(sheet).rows));
                    }
                    int added = 0;
                    for (Map.Entry<String, ExtSettings.ExtMapping> e : ExtSettings.readLegacyMappings(mappingsFile).entrySet()) {
                        if (merged.putIfAbsent(e.getKey(), e.getValue()) == null) added++;
                    }
                    SettingsFile.writeRows(wb, SettingsFile.SAVED_EXT_SHEET, ExtSettings.MAPPING_HEADER,
                            ExtSettings.mappingRows(merged.values()));
                    migrated.add(mappingsFile);
                    summary.add(added + " saved EXT");
                }
                if (Files.isRegularFile(managementFile)) {
                    List<String> names = new ArrayList<>();
                    org.apache.poi.ss.usermodel.Sheet sheet = wb.getSheet(SettingsFile.MANAGEMENT_SHEET);
                    if (sheet != null) {
                        for (List<String> row : SettingsFile.readSheet(sheet).rows) {
                            if (!row.isEmpty() && !row.get(0).isBlank()) names.add(row.get(0).trim());
                        }
                    }
                    Set<String> keys = new HashSet<>();
                    for (String n : names) keys.add(ExtSettings.personKey(n));
                    int added = 0;
                    for (String n : ExtSettings.readLegacyManagement(managementFile)) {
                        if (keys.add(ExtSettings.personKey(n))) {
                            names.add(n);
                            added++;
                        }
                    }
                    SettingsFile.writeRows(wb, SettingsFile.MANAGEMENT_SHEET, ExtSettings.MANAGEMENT_HEADER,
                            ExtSettings.managementRows(names));
                    migrated.add(managementFile);
                    summary.add(added + " management name(s)");
                }
                if (Files.isRegularFile(holidaysFile)) {
                    List<List<String>> rows = new ArrayList<>();
                    org.apache.poi.ss.usermodel.Sheet sheet = wb.getSheet(SettingsFile.BANK_HOLIDAYS_SHEET);
                    if (sheet != null) {
                        rows.addAll(SettingsFile.readSheet(sheet).rows);
                    }
                    Set<String> dates = new HashSet<>();
                    for (List<String> row : rows) dates.add(row.isEmpty() ? "" : row.get(0).trim());
                    int added = 0;
                    for (List<String> row : BankHolidays.readLegacyRows(holidaysFile)) {
                        if (dates.add(row.get(0))) {
                            rows.add(row);
                            added++;
                        }
                    }
                    SettingsFile.writeRows(wb, SettingsFile.BANK_HOLIDAYS_SHEET, BankHolidays.HEADER, rows);
                    BankHolidays.keepDatesAsText(wb);
                    migrated.add(holidaysFile);
                    summary.add(added + " bank holiday(s)");
                }
            });
        } catch (IOException e) {
            log.accept("! Could not copy the settings of " + folder + " into " + SettingsFile.NAME
                    + " (" + e.getMessage() + "); trying again at the next start.");
            return;
        }

        for (Path file : migrated) {
            try {
                Files.move(file, file.resolveSibling(file.getFileName() + ".migrated"), StandardCopyOption.REPLACE_EXISTING);
            } catch (IOException e) {
                log.accept("! Could not rename " + file + " after copying it: " + e.getMessage());
            }
        }
        log.accept("Settings of " + folder + " copied into " + SettingsFile.editableFile().getAbsolutePath()
                + ": " + String.join(", ", summary) + " added. Commit and push " + SettingsFile.NAME + " to share them.");
    }
}
