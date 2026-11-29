package invoicing.view;

import invoicing.Helper.BankHolidays;
import invoicing.Helper.ExtSettings;
import invoicing.Helper.ExtSettings.ExtMapping;
import invoicing.Helper.SettingsFile;
import invoicing.service.ext.ExtMappingPrompt;

import javax.swing.*;
import javax.swing.border.EmptyBorder;
import javax.swing.table.DefaultTableModel;
import java.awt.*;
import java.io.File;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.HashSet;
import java.util.List;
import java.util.Set;
import java.util.concurrent.atomic.AtomicBoolean;

/**
 * Dialogs of the EXT module: the prompt for projects without a saved EXT, and the Settings
 * dialog that shows and edits every sheet of Settings.xlsx.
 */
public final class ExtDialogs {

    private static final String[] MAPPING_COLUMNS = {"Name in data", "Project Client", "Project EXT", "Descr EXT"};

    private ExtDialogs() {
    }

    /** Prompt shown during a run, from the worker thread, for projects that have no saved EXT. */
    public static ExtMappingPrompt prompt(Component parent) {
        return missing -> {
            AtomicBoolean confirmed = new AtomicBoolean(false);
            Runnable show = () -> confirmed.set(showMissingDialog(parent, missing));
            try {
                if (SwingUtilities.isEventDispatchThread()) {
                    show.run();
                } else {
                    SwingUtilities.invokeAndWait(show);
                }
            } catch (Exception e) {
                return false;
            }
            return confirmed.get();
        };
    }

    private static boolean showMissingDialog(Component parent, List<ExtMapping> missing) {
        DefaultTableModel model = new DefaultTableModel(MAPPING_COLUMNS, 0) {
            @Override
            public boolean isCellEditable(int row, int column) {
                return column > 0;
            }
        };
        for (ExtMapping m : missing) {
            String ext = "Pending".equalsIgnoreCase(m.getProjectExt()) ? "" : m.getProjectExt();
            model.addRow(new Object[]{m.getSourceName(), m.getProjectClient(), ext, m.getDescrExt()});
        }
        JTable table = createTable(model);

        JLabel intro = new JLabel("<html>These projects have no saved Project EXT yet. Fill in Project EXT and Descr EXT;"
                + " they will be saved and reused next time.<br>Rows left without a Project EXT stay <b>Pending</b>"
                + " and will be asked again.</html>");
        intro.setBorder(new EmptyBorder(0, 0, 8, 0));

        JPanel panel = new JPanel(new BorderLayout());
        panel.add(intro, BorderLayout.NORTH);
        JScrollPane scroll = new JScrollPane(table);
        scroll.setPreferredSize(new Dimension(900, Math.min(400, 60 + missing.size() * 26)));
        panel.add(scroll, BorderLayout.CENTER);

        int choice = JOptionPane.showOptionDialog(parent, panel, "Missing Project EXT",
                JOptionPane.OK_CANCEL_OPTION, JOptionPane.PLAIN_MESSAGE, null,
                new Object[]{"Save", "Skip"}, "Save");
        stopEditing(table);
        if (choice != 0) {
            return false;
        }
        for (int i = 0; i < missing.size(); i++) {
            ExtMapping m = missing.get(i);
            m.setProjectClient(str(model.getValueAt(i, 1)));
            m.setProjectExt(str(model.getValueAt(i, 2)));
            m.setDescrExt(str(model.getValueAt(i, 3)));
        }
        return true;
    }

    /** Tab hints of the known sheets of Settings.xlsx. */
    private static String hint(String sheet) {
        switch (sheet) {
            case SettingsFile.RATE_SHEET:
                return "Rate per Group ID.";
            case SettingsFile.TEAMS_SHEET:
                return "Group ID of each employee. New employees are also added here during a run.";
            case SettingsFile.PROJECTS_SHEET:
                return "Project Client, Project EXT and Descr EXT used by the Monthly report.";
            case SettingsFile.SAVED_EXT_SHEET:
                return "\"Name in data\" is the project name read from the Facturación sheet.";
            case SettingsFile.MANAGEMENT_SHEET:
                return "Management team, not counted in the FTE column (one name per row).";
            case SettingsFile.BANK_HOLIDAYS_SHEET:
                return "<html>Moroccan bank holidays, shown as a blue \"F\" in the Monthly report. "
                        + "<b>dd/MM</b> repeats every year; <b>dd/MM/yyyy</b> is that year only "
                        + "(add Eid and the Prophet's birthday each year).</html>";
            default:
                return "Sheet " + sheet + " of " + SettingsFile.NAME + ".";
        }
    }

    /** One tab of the Settings dialog: a sheet of Settings.xlsx. */
    private static final class SheetTab {
        final String name;
        final List<String> header;
        final DefaultTableModel model;
        final JTable table;

        SheetTab(String name, List<String> header, List<List<String>> rows) {
            this.name = name;
            this.header = header;
            String[] columns = new String[header.size()];
            for (int c = 0; c < columns.length; c++) {
                columns[c] = header.get(c).isEmpty() ? "Column " + (c + 1) : header.get(c);
            }
            model = new DefaultTableModel(columns, 0);
            for (List<String> row : rows) {
                model.addRow(row.toArray());
            }
            table = new JTable(model);
            table.setRowHeight(24);
            table.setAutoCreateRowSorter(true);
            table.putClientProperty("terminateEditOnFocusLost", Boolean.TRUE);
        }

        List<List<String>> rows() {
            stopEditing(table);
            List<List<String>> rows = new ArrayList<>();
            for (int r = 0; r < model.getRowCount(); r++) {
                List<String> row = new ArrayList<>();
                boolean blank = true;
                for (int c = 0; c < model.getColumnCount(); c++) {
                    String v = str(model.getValueAt(r, c));
                    row.add(v);
                    blank &= v.isEmpty();
                }
                if (!blank) rows.add(row);
            }
            return rows;
        }

        JPanel panel() {
            JButton addRow = new JButton("Add row");
            JButton removeRows = new JButton("Remove selected");
            addRow.addActionListener(e -> {
                stopEditing(table);
                model.addRow(new Object[model.getColumnCount()]);
                int last = table.convertRowIndexToView(model.getRowCount() - 1);
                table.scrollRectToVisible(table.getCellRect(last, 0, true));
            });
            removeRows.addActionListener(e -> {
                stopEditing(table);
                int[] selected = table.getSelectedRows();
                int[] modelRows = new int[selected.length];
                for (int i = 0; i < selected.length; i++) modelRows[i] = table.convertRowIndexToModel(selected[i]);
                Arrays.sort(modelRows);
                for (int i = modelRows.length - 1; i >= 0; i--) model.removeRow(modelRows[i]);
            });
            JPanel buttons = new JPanel(new FlowLayout(FlowLayout.LEFT));
            buttons.add(addRow);
            buttons.add(removeRows);
            if (SettingsFile.BANK_HOLIDAYS_SHEET.equals(name)) {
                JButton reset = new JButton("Restore fixed-date holidays");
                reset.addActionListener(e -> {
                    stopEditing(table);
                    model.setRowCount(0);
                    for (List<String> row : BankHolidays.DEFAULT_ROWS) model.addRow(row.toArray());
                });
                buttons.add(reset);
            }
            JLabel info = new JLabel(hint(name));
            info.setBorder(new EmptyBorder(0, 0, 6, 0));
            JPanel panel = new JPanel(new BorderLayout());
            panel.setBorder(new EmptyBorder(8, 8, 8, 8));
            panel.add(info, BorderLayout.NORTH);
            panel.add(new JScrollPane(table), BorderLayout.CENTER);
            panel.add(buttons, BorderLayout.SOUTH);
            return panel;
        }
    }

    /**
     * Settings dialog opened from the dashboard: one tab per sheet of Settings.xlsx, all editable,
     * saved back into the workbook.
     */
    public static void showSettings(Component parent) {
        List<SettingsFile.SheetData> sheets;
        try {
            sheets = SettingsFile.readAllSheets();
        } catch (Exception ex) {
            JOptionPane.showMessageDialog(parent, "Unable to read " + SettingsFile.describeSource() + ":\n" + ex.getMessage(),
                    "Error", JOptionPane.ERROR_MESSAGE);
            return;
        }

        List<SheetTab> tabs = new ArrayList<>();
        Set<String> present = new HashSet<>();
        for (SettingsFile.SheetData sheet : sheets) {
            present.add(sheet.name);
            List<String> header = sheet.header;
            if (SettingsFile.SAVED_EXT_SHEET.equals(sheet.name)) header = ExtSettings.MAPPING_HEADER;
            if (SettingsFile.MANAGEMENT_SHEET.equals(sheet.name)) header = ExtSettings.MANAGEMENT_HEADER;
            if (SettingsFile.BANK_HOLIDAYS_SHEET.equals(sheet.name)) header = BankHolidays.HEADER;
            tabs.add(new SheetTab(sheet.name, header, sheet.rows));
        }
        // Settings sheets missing from an older workbook, with their defaults.
        if (!present.contains(SettingsFile.SAVED_EXT_SHEET)) {
            tabs.add(new SheetTab(SettingsFile.SAVED_EXT_SHEET, ExtSettings.MAPPING_HEADER, List.of()));
        }
        if (!present.contains(SettingsFile.MANAGEMENT_SHEET)) {
            List<List<String>> rows = new ArrayList<>();
            for (String n : ExtSettings.DEFAULT_MANAGEMENT) rows.add(List.of(n));
            tabs.add(new SheetTab(SettingsFile.MANAGEMENT_SHEET, ExtSettings.MANAGEMENT_HEADER, rows));
        }
        if (!present.contains(SettingsFile.BANK_HOLIDAYS_SHEET)) {
            tabs.add(new SheetTab(SettingsFile.BANK_HOLIDAYS_SHEET, BankHolidays.HEADER, BankHolidays.DEFAULT_ROWS));
        }

        JTabbedPane pane = new JTabbedPane();
        for (SheetTab tab : tabs) {
            pane.addTab(tab.name, tab.panel());
        }
        pane.setPreferredSize(new Dimension(950, 480));
        JLabel footer = new JLabel("<html>Saved in " + SettingsFile.editableFile().getAbsolutePath()
                + ". Commit and push " + SettingsFile.NAME + " to share the changes with the team.</html>");
        footer.setBorder(new EmptyBorder(8, 0, 0, 0));
        JPanel content = new JPanel(new BorderLayout());
        content.add(pane, BorderLayout.CENTER);
        content.add(footer, BorderLayout.SOUTH);

        int choice = JOptionPane.showOptionDialog(parent, content, "Settings",
                JOptionPane.OK_CANCEL_OPTION, JOptionPane.PLAIN_MESSAGE, null,
                new Object[]{"Save", "Cancel"}, "Save");
        if (choice != 0) {
            return;
        }

        List<String> invalidHolidays = new ArrayList<>();
        try {
            File saved = SettingsFile.update(wb -> {
                for (SheetTab tab : tabs) {
                    List<List<String>> rows = tab.rows();
                    SettingsFile.writeRows(wb, tab.name, tab.header, rows);
                    if (SettingsFile.BANK_HOLIDAYS_SHEET.equals(tab.name)) {
                        BankHolidays.keepDatesAsText(wb);
                        invalidHolidays.addAll(BankHolidays.invalidDates(rows));
                    }
                }
            });
            if (invalidHolidays.isEmpty()) {
                JOptionPane.showMessageDialog(parent, "Settings saved in " + saved.getAbsolutePath()
                        + ".\nCommit and push " + SettingsFile.NAME + " to share them.");
            } else {
                JOptionPane.showMessageDialog(parent, "Settings saved in " + saved.getAbsolutePath()
                                + ".\n\nThese bank holiday dates aren't dd/MM or dd/MM/yyyy and are ignored:\n"
                                + String.join("\n", invalidHolidays),
                        "Settings", JOptionPane.WARNING_MESSAGE);
            }
        } catch (Exception ex) {
            JOptionPane.showMessageDialog(parent, "Unable to save the settings (is " + SettingsFile.NAME
                            + " open in Excel?):\n" + ex.getMessage(), "Error", JOptionPane.ERROR_MESSAGE);
        }
    }

    private static JTable createTable(DefaultTableModel model) {
        JTable table = new JTable(model);
        table.setRowHeight(24);
        table.setAutoCreateRowSorter(true);
        table.putClientProperty("terminateEditOnFocusLost", Boolean.TRUE);
        table.getColumnModel().getColumn(0).setPreferredWidth(200);
        table.getColumnModel().getColumn(1).setPreferredWidth(200);
        table.getColumnModel().getColumn(2).setPreferredWidth(160);
        table.getColumnModel().getColumn(3).setPreferredWidth(320);
        return table;
    }

    private static void stopEditing(JTable table) {
        if (table.isEditing() && table.getCellEditor() != null) {
            table.getCellEditor().stopCellEditing();
        }
    }

    private static String str(Object o) {
        return o == null ? "" : o.toString().trim();
    }
}
