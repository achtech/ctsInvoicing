package invoicing.view;

import invoicing.Helper.BankHolidays;
import invoicing.Helper.ExtSettings;
import invoicing.Helper.ExtSettings.ExtMapping;
import invoicing.service.ext.ExtMappingPrompt;

import javax.swing.*;
import javax.swing.border.EmptyBorder;
import javax.swing.table.DefaultTableModel;
import java.awt.*;
import java.util.ArrayList;
import java.util.Arrays;
import java.util.List;
import java.util.concurrent.atomic.AtomicBoolean;

/**
 * Dialogs of the EXT module: the prompt for projects without a saved EXT, and the settings
 * dialog to edit the saved EXT mappings and the management list excluded from the FTE.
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

    /** Settings dialog opened from the dashboard. */
    public static void showSettings(Component parent) {
        ExtSettings settings = new ExtSettings();

        // --- EXT mappings tab
        DefaultTableModel model = new DefaultTableModel(MAPPING_COLUMNS, 0);
        for (ExtMapping m : settings.loadMappings().values()) {
            model.addRow(new Object[]{m.getSourceName(), m.getProjectClient(), m.getProjectExt(), m.getDescrExt()});
        }
        JTable table = createTable(model);
        JButton addRow = new JButton("Add row");
        JButton removeRows = new JButton("Remove selected");
        addRow.addActionListener(e -> model.addRow(new Object[]{"", "", "", ""}));
        removeRows.addActionListener(e -> {
            stopEditing(table);
            int[] rows = table.getSelectedRows();
            for (int i = rows.length - 1; i >= 0; i--) {
                model.removeRow(table.convertRowIndexToModel(rows[i]));
            }
        });
        JPanel mappingButtons = new JPanel(new FlowLayout(FlowLayout.LEFT));
        mappingButtons.add(addRow);
        mappingButtons.add(removeRows);
        JPanel mappingPanel = new JPanel(new BorderLayout());
        mappingPanel.setBorder(new EmptyBorder(8, 8, 8, 8));
        mappingPanel.add(new JLabel("\"Name in data\" is the project name read from the Facturación sheet."), BorderLayout.NORTH);
        mappingPanel.add(new JScrollPane(table), BorderLayout.CENTER);
        mappingPanel.add(mappingButtons, BorderLayout.SOUTH);

        // --- Management tab
        JTextArea managementArea = new JTextArea(String.join("\n", settings.loadManagement()), 12, 40);
        managementArea.setFont(new Font("Segoe UI", Font.PLAIN, 13));
        JPanel managementPanel = new JPanel(new BorderLayout());
        managementPanel.setBorder(new EmptyBorder(8, 8, 8, 8));
        managementPanel.add(new JLabel("Management team, not counted in the FTE column (one name per line):"), BorderLayout.NORTH);
        managementPanel.add(new JScrollPane(managementArea), BorderLayout.CENTER);

        // --- Bank holidays tab
        BankHolidays bankHolidays = new BankHolidays();
        JTextArea holidaysArea = new JTextArea(bankHolidays.loadText(), 12, 40);
        holidaysArea.setFont(new Font("Consolas", Font.PLAIN, 13));
        JButton resetHolidays = new JButton("Restore fixed-date holidays");
        resetHolidays.addActionListener(e -> holidaysArea.setText(BankHolidays.DEFAULT_TEXT));
        JPanel holidaysButtons = new JPanel(new FlowLayout(FlowLayout.LEFT));
        holidaysButtons.add(resetHolidays);
        JPanel holidaysPanel = new JPanel(new BorderLayout());
        holidaysPanel.setBorder(new EmptyBorder(8, 8, 8, 8));
        holidaysPanel.add(new JLabel("<html>Moroccan bank holidays, shown as a blue \"F\" in the Monthly report. "
                + "<b>dd/MM</b> repeats every year; <b>dd/MM/yyyy</b> is that year only "
                + "(add Eid and the Prophet's birthday each year).</html>"), BorderLayout.NORTH);
        holidaysPanel.add(new JScrollPane(holidaysArea), BorderLayout.CENTER);
        holidaysPanel.add(holidaysButtons, BorderLayout.SOUTH);

        JTabbedPane tabs = new JTabbedPane();
        tabs.addTab("Saved EXT", mappingPanel);
        tabs.addTab("Management (FTE)", managementPanel);
        tabs.addTab("Bank holidays", holidaysPanel);
        tabs.setPreferredSize(new Dimension(950, 480));

        int choice = JOptionPane.showOptionDialog(parent, tabs, "Settings",
                JOptionPane.OK_CANCEL_OPTION, JOptionPane.PLAIN_MESSAGE, null,
                new Object[]{"Save", "Cancel"}, "Save");
        stopEditing(table);
        if (choice != 0) {
            return;
        }

        List<ExtMapping> mappings = new ArrayList<>();
        for (int i = 0; i < model.getRowCount(); i++) {
            ExtMapping m = new ExtMapping(str(model.getValueAt(i, 0)), str(model.getValueAt(i, 1)),
                    str(model.getValueAt(i, 2)), str(model.getValueAt(i, 3)));
            if (!m.getSourceName().isEmpty()) {
                mappings.add(m);
            }
        }
        try {
            settings.saveMappings(mappings);
            settings.saveManagement(Arrays.asList(managementArea.getText().split("\\R")));
            bankHolidays.saveText(holidaysArea.getText());
            List<String> invalid = BankHolidays.invalidLines(holidaysArea.getText());
            if (invalid.isEmpty()) {
                JOptionPane.showMessageDialog(parent, "Settings saved in " + settings.getFolder());
            } else {
                JOptionPane.showMessageDialog(parent, "Settings saved in " + settings.getFolder()
                                + ".\n\nThese bank holiday lines aren't dates and are ignored:\n" + String.join("\n", invalid),
                        "Settings", JOptionPane.WARNING_MESSAGE);
            }
        } catch (Exception ex) {
            JOptionPane.showMessageDialog(parent, "Unable to save the settings:\n" + ex.getMessage(),
                    "Error", JOptionPane.ERROR_MESSAGE);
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
