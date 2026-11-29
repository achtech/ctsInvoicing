package invoicing.view;

import invoicing.Helper.SettingsFile;
import invoicing.Helper.SettingsMigration;
import invoicing.Helper.ReferenceData;
import invoicing.service.UnifiedExecutionService;
import invoicing.service.rate.GroupAssigner;

import javax.swing.*;
import javax.swing.border.Border;
import javax.swing.border.CompoundBorder;
import javax.swing.border.EmptyBorder;
import javax.swing.border.LineBorder;
import javax.swing.filechooser.FileNameExtensionFilter;
import javax.swing.table.AbstractTableModel;
import javax.swing.table.DefaultTableCellRenderer;
import javax.swing.text.BadLocationException;
import javax.swing.text.SimpleAttributeSet;
import javax.swing.text.StyleConstants;
import javax.swing.text.StyledDocument;
import java.awt.*;
import java.awt.datatransfer.DataFlavor;
import java.awt.geom.Ellipse2D;
import java.io.File;
import java.io.IOException;
import java.io.InputStream;
import java.util.ArrayList;
import java.util.List;
import java.util.Locale;
import java.util.prefs.Preferences;

/**
 * Main window: input files (with a check per file), settings, one "Run all" button,
 * a result card per module (Rate, ExtCode, Month) and a filterable log.
 */
public class InvoicingDashboard extends JFrame {

    static final Color ACCENT = new Color(41, 128, 185);
    static final Color SUCCESS = new Color(39, 140, 80);
    static final Color WARNING = new Color(176, 108, 0);
    static final Color DANGER = new Color(192, 57, 43);
    static final Color MUTED = new Color(110, 110, 110);
    static final Color BORDER = new Color(218, 220, 224);
    static final Color PAGE = new Color(244, 245, 247);
    static final Color TEXT = new Color(33, 37, 41);
    static final Font MAIN_FONT = new Font("Segoe UI", Font.PLAIN, 13);
    static final Font SMALL_FONT = new Font("Segoe UI", Font.PLAIN, 12);
    static final Font BOLD_FONT = new Font("Segoe UI", Font.BOLD, 13);
    static final Font TITLE_FONT = new Font("Segoe UI", Font.BOLD, 15);

    public InvoicingDashboard() {
        setTitle("CTS Invoicing");
        setDefaultCloseOperation(JFrame.EXIT_ON_CLOSE);
        setSize(1120, 880);
        setMinimumSize(new Dimension(940, 720));
        setLocationRelativeTo(null);
        add(new DashboardPanel());
    }

    // ---------------------------------------------------------------- small UI helpers

    static JPanel card() {
        JPanel panel = new JPanel();
        panel.setBackground(Color.WHITE);
        panel.setBorder(new CompoundBorder(new LineBorder(BORDER, 1, true), new EmptyBorder(10, 12, 10, 12)));
        return panel;
    }

    static JLabel sectionLabel(String text) {
        JLabel label = new JLabel(text);
        label.setFont(BOLD_FONT);
        label.setForeground(TEXT);
        return label;
    }

    static JLabel mutedLabel(String text) {
        JLabel label = new JLabel(text);
        label.setFont(SMALL_FONT);
        label.setForeground(MUTED);
        return label;
    }

    static JButton button(String text) {
        JButton button = new JButton(text);
        button.setFont(MAIN_FONT);
        button.setFocusPainted(false);
        return button;
    }

    static JButton primaryButton(String text) {
        JButton button = new JButton(text);
        button.setFont(new Font("Segoe UI", Font.BOLD, 14));
        button.setBackground(ACCENT);
        button.setForeground(Color.WHITE);
        button.setFocusPainted(false);
        button.setBorder(new CompoundBorder(new LineBorder(ACCENT.darker(), 1, true), new EmptyBorder(7, 26, 7, 26)));
        return button;
    }

    static JButton linkButton(String text) {
        JButton button = new JButton(text);
        button.setFont(MAIN_FONT);
        button.setForeground(ACCENT);
        button.setBorderPainted(false);
        button.setContentAreaFilled(false);
        button.setFocusPainted(false);
        button.setMargin(new Insets(0, 0, 0, 0));
        button.setBorder(new EmptyBorder(0, 0, 0, 0));
        button.setCursor(Cursor.getPredefinedCursor(Cursor.HAND_CURSOR));
        return button;
    }

    static String escapeHtml(String value) {
        if (value == null) {
            return "";
        }
        return value.replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;");
    }

    /** A small filled circle used as a status marker. */
    static final class DotIcon implements Icon {
        private Color color;

        DotIcon(Color color) {
            this.color = color;
        }

        void setColor(Color color) {
            this.color = color;
        }

        @Override
        public void paintIcon(Component c, Graphics g, int x, int y) {
            Graphics2D g2 = (Graphics2D) g.create();
            g2.setRenderingHint(RenderingHints.KEY_ANTIALIASING, RenderingHints.VALUE_ANTIALIAS_ON);
            g2.setColor(color);
            g2.fill(new Ellipse2D.Double(x, y + 1, 10, 10));
            g2.dispose();
        }

        @Override
        public int getIconWidth() {
            return 10;
        }

        @Override
        public int getIconHeight() {
            return 12;
        }
    }

    /** Thin flat progress bar (the Nimbus one is orange with unreadable text). */
    static final class ProgressStrip extends JComponent {
        private double fraction;
        private Color color = ACCENT;

        ProgressStrip() {
            setPreferredSize(new Dimension(200, 8));
        }

        void set(double fraction, Color color) {
            this.fraction = Math.max(0, Math.min(1, fraction));
            this.color = color;
            repaint();
        }

        @Override
        protected void paintComponent(Graphics g) {
            Graphics2D g2 = (Graphics2D) g.create();
            g2.setRenderingHint(RenderingHints.KEY_ANTIALIASING, RenderingHints.VALUE_ANTIALIAS_ON);
            int h = getHeight();
            g2.setColor(new Color(226, 228, 232));
            g2.fillRoundRect(0, 0, getWidth(), h, h, h);
            g2.setColor(color);
            g2.fillRoundRect(0, 0, (int) Math.round(getWidth() * fraction), h, h, h);
            g2.dispose();
        }
    }

    // ---------------------------------------------------------------- input files table

    enum FileStatus {
        CHECKING("Checking", MUTED), READY("Ready", SUCCESS), CHECK("Check", WARNING), ERROR("Can't open", DANGER);

        final String label;
        final Color color;

        FileStatus(String label, Color color) {
            this.label = label;
            this.color = color;
        }
    }

    static final class FileRow {
        final File file;
        String rateSheet = "";
        String months = "";
        FileStatus status = FileStatus.CHECKING;
        String note = "";

        FileRow(File file) {
            this.file = file;
        }
    }

    static final class FileTableModel extends AbstractTableModel {
        private static final String[] COLUMNS = {"File", "Rate sheet (after Ajustes)", "Months", "Status"};
        final List<FileRow> rows = new ArrayList<>();

        @Override
        public int getRowCount() {
            return rows.size();
        }

        @Override
        public int getColumnCount() {
            return COLUMNS.length;
        }

        @Override
        public String getColumnName(int column) {
            return COLUMNS[column];
        }

        @Override
        public Object getValueAt(int rowIndex, int columnIndex) {
            FileRow row = rows.get(rowIndex);
            switch (columnIndex) {
                case 0:
                    return row.file.getName();
                case 1:
                    return row.rateSheet;
                case 2:
                    return row.months;
                default:
                    return row.status;
            }
        }

        boolean contains(File file) {
            for (FileRow row : rows) {
                if (row.file.equals(file)) {
                    return true;
                }
            }
            return false;
        }

        List<File> files() {
            List<File> files = new ArrayList<>();
            for (FileRow row : rows) {
                files.add(row.file);
            }
            return files;
        }
    }

    // ---------------------------------------------------------------- module result card

    static final class ModuleCard extends JPanel {
        private final DotIcon dot = new DotIcon(BORDER);
        private final JLabel title;
        private final JLabel badge = new JLabel();
        private final JLabel summary = mutedLabel("Not run yet");
        private final JLabel check = new JLabel();
        private final JButton open;
        private File output;
        int warnings;

        ModuleCard(String name, String openText) {
            setLayout(new BorderLayout(0, 6));
            setBackground(Color.WHITE);
            setBorder(new CompoundBorder(new LineBorder(BORDER, 1, true), new EmptyBorder(10, 12, 10, 12)));

            title = new JLabel(name, dot, SwingConstants.LEFT);
            title.setFont(BOLD_FONT);
            title.setIconTextGap(8);
            badge.setFont(SMALL_FONT);
            badge.setForeground(WARNING);

            JPanel top = new JPanel(new BorderLayout());
            top.setOpaque(false);
            top.add(title, BorderLayout.WEST);
            top.add(badge, BorderLayout.EAST);

            open = linkButton(openText);
            open.setHorizontalAlignment(SwingConstants.LEFT);
            open.setVisible(false);
            open.addActionListener(e -> openFile(this, output));

            check.setFont(SMALL_FONT);
            check.setIconTextGap(6);
            check.setVisible(false);

            JPanel bottom = new JPanel(new BorderLayout(0, 4));
            bottom.setOpaque(false);
            bottom.add(summary, BorderLayout.NORTH);
            bottom.add(check, BorderLayout.CENTER);
            bottom.add(open, BorderLayout.SOUTH);

            add(top, BorderLayout.NORTH);
            add(bottom, BorderLayout.CENTER);
        }

        void reset() {
            warnings = 0;
            output = null;
            dot.setColor(BORDER);
            summary.setText("Waiting");
            badge.setText("");
            check.setVisible(false);
            open.setVisible(false);
            repaint();
        }

        /** Shows a control check, e.g. "Sums are equal"; the full message is in the tooltip. */
        void checked(boolean ok, String message) {
            int colon = message.indexOf(':');
            check.setText(colon > 0 ? message.substring(0, colon) : message);
            check.setToolTipText(message);
            check.setForeground(ok ? SUCCESS : WARNING);
            check.setIcon(new DotIcon(ok ? SUCCESS : WARNING));
            check.setVisible(true);
            revalidate();
            repaint();
        }

        void running() {
            dot.setColor(ACCENT);
            summary.setText("Running…");
            repaint();
        }

        void addWarning() {
            warnings++;
            badge.setText(warnings + (warnings == 1 ? " warning" : " warnings"));
        }

        void finished(boolean success, String text, File output) {
            this.output = output;
            dot.setColor(success ? (warnings > 0 ? WARNING : SUCCESS) : DANGER);
            summary.setText(text);
            summary.setForeground(success ? MUTED : DANGER);
            open.setVisible(output != null && output.exists());
            repaint();
        }
    }

    static void openFile(Component parent, File file) {
        if (file == null || !file.exists()) {
            JOptionPane.showMessageDialog(parent, "This file or folder doesn't exist anymore.", "Open", JOptionPane.WARNING_MESSAGE);
            return;
        }
        try {
            Desktop.getDesktop().open(file);
        } catch (IOException | UnsupportedOperationException e) {
            JOptionPane.showMessageDialog(parent, "Couldn't open:\n" + file.getAbsolutePath(), "Open", JOptionPane.ERROR_MESSAGE);
        }
    }

    // ---------------------------------------------------------------- log

    enum LogKind { INFO, SUCCESS, WARNING, TEAMS }

    static final class LogEntry {
        final String text;
        final LogKind kind;

        LogEntry(String text, LogKind kind) {
            this.text = text;
            this.kind = kind;
        }
    }

    static LogKind classify(String message) {
        String m = message.trim();
        if (m.contains("added to Teams") || m.contains("Teams group changed")) {
            return LogKind.TEAMS;
        }
        if (m.startsWith("!") || m.contains("Warning") || m.contains("Error") || m.contains("Failed")) {
            return LogKind.WARNING;
        }
        if (m.startsWith(">") || m.contains("EXECUTION COMPLETED")) {
            return LogKind.SUCCESS;
        }
        return LogKind.INFO;
    }

    // ---------------------------------------------------------------- main panel

    static final class DashboardPanel extends JPanel {
        private final Preferences prefs = Preferences.userNodeForPackage(InvoicingDashboard.class);

        private final FileTableModel fileModel = new FileTableModel();
        private final JTable fileTable = new JTable(fileModel);

        private final JTextField targetDirField = new JTextField();
        private final JTextField sourceDirField = new JTextField();
        private final JTextField clienteField = new JTextField();
        private final JTextField proyectoField = new JTextField();
        private final JToggleButton autoMonths = new JToggleButton("Auto");
        private final JToggleButton manualMonths = new JToggleButton("Manual");
        private final JSpinner monthsSpinner = new JSpinner(new SpinnerNumberModel(3, 1, 12, 1));
        private final JLabel monthsHint = mutedLabel("");

        private final JButton runBtn = primaryButton("Run all");
        private final ProgressStrip progress = new ProgressStrip();
        private final JLabel runStatus = mutedLabel("Ready");
        private final JLabel validation = new JLabel(" ");
        private final JButton openOutputBtn = linkButton("Open output folder");

        private final ModuleCard[] modules = {
                new ModuleCard("Rate", "Open report"),
                new ModuleCard("ExtCode", "Open report"),
                new ModuleCard("Month", "Open folder")
        };
        private int currentModule = -1;

        private final JLabel ratesInfo = mutedLabel(SettingsFile.NAME);

        private final List<LogEntry> logEntries = new ArrayList<>();
        private final JTextPane logPane = new JTextPane();
        private final JToggleButton logAll = new JToggleButton("All");
        private final JToggleButton logWarnings = new JToggleButton("Warnings (0)");
        private final JToggleButton logTeams = new JToggleButton("Teams changes (0)");

        private File lastMainOutputFolder;
        private long runStartNanos;

        DashboardPanel() {
            setLayout(new BorderLayout());
            setBackground(PAGE);

            add(buildHeader(), BorderLayout.NORTH);

            JPanel body = new JPanel(new GridBagLayout());
            body.setBackground(PAGE);
            body.setBorder(new EmptyBorder(12, 14, 14, 14));
            GridBagConstraints gbc = new GridBagConstraints();
            gbc.gridx = 0;
            gbc.fill = GridBagConstraints.BOTH;
            gbc.weightx = 1;

            gbc.gridy = 0;
            gbc.weighty = 0.35;
            gbc.insets = new Insets(0, 0, 10, 0);
            body.add(buildFilesSection(), gbc);

            gbc.gridy = 1;
            gbc.weighty = 0;
            body.add(buildSettingsSection(), gbc);

            gbc.gridy = 2;
            body.add(buildRunBar(), gbc);

            gbc.gridy = 3;
            body.add(buildResultsSection(), gbc);

            gbc.gridy = 4;
            gbc.weighty = 0.65;
            gbc.insets = new Insets(0, 0, 0, 0);
            body.add(buildLogSection(), gbc);

            add(body, BorderLayout.CENTER);

            loadState();
            new Thread(() -> {
                // Settings saved in ~/.ctsinvoicing by older versions are copied once into Settings.xlsx.
                SettingsMigration.migrate(message -> SwingUtilities.invokeLater(() -> addLog(message)));
                SwingUtilities.invokeLater(this::refreshRatesInfo);
            }, "settings-migration").start();
        }

        // ------------------------------------------------------------ sections

        private JComponent buildHeader() {
            JPanel header = new JPanel(new BorderLayout());
            header.setBackground(Color.WHITE);
            header.setBorder(new CompoundBorder(new MatteBorderBottom(), new EmptyBorder(10, 16, 10, 16)));

            JLabel title = new JLabel("CTS Invoicing");
            title.setFont(TITLE_FONT);
            title.setForeground(TEXT);
            header.add(title, BorderLayout.WEST);

            JPanel right = new JPanel(new FlowLayout(FlowLayout.RIGHT, 10, 0));
            right.setOpaque(false);
            right.add(ratesInfo);
            JButton openRates = linkButton("Open Settings.xlsx");
            openRates.addActionListener(e -> {
                File rates = SettingsFile.editableFile();
                if (!rates.isFile()) {
                    JOptionPane.showMessageDialog(this,
                            "There's no editable Settings.xlsx yet; the copy inside the application is used.\n"
                                    + "It's created at " + rates.getAbsolutePath() + " the first time a setting is saved.",
                            SettingsFile.NAME, JOptionPane.INFORMATION_MESSAGE);
                    return;
                }
                openFile(this, rates);
            });
            right.add(openRates);
            JButton settingsFolder = linkButton("Settings folder");
            settingsFolder.setToolTipText("Choose the folder (for example a synced OneDrive folder) that holds Settings.xlsx");
            settingsFolder.addActionListener(e -> {
                if (SettingsFolderDialog.change(this)) {
                    addLog("Settings.xlsx: " + SettingsFile.editableFile().getAbsolutePath());
                    refreshRatesInfo();
                }
            });
            right.add(settingsFolder);
            JButton extSettings = linkButton("Settings");
            extSettings.setToolTipText("Every sheet of Settings.xlsx: Rate, Teams, Projects, Saved EXT, Management FTE and Bank Holidays");
            extSettings.addActionListener(e -> {
                ExtDialogs.showSettings(this);
                refreshRatesInfo();
            });
            right.add(extSettings);
            header.add(right, BorderLayout.EAST);
            return header;
        }

        private JComponent buildFilesSection() {
            JPanel section = card();
            section.setLayout(new BorderLayout(0, 8));

            JPanel top = new JPanel(new BorderLayout());
            top.setOpaque(false);
            JPanel titleRow = new JPanel(new FlowLayout(FlowLayout.LEFT, 8, 0));
            titleRow.setOpaque(false);
            titleRow.add(sectionLabel("1 · Input files"));
            titleRow.add(mutedLabel("Drop .xlsx files here or use Add"));
            top.add(titleRow, BorderLayout.WEST);

            JPanel buttons = new JPanel(new FlowLayout(FlowLayout.RIGHT, 6, 0));
            buttons.setOpaque(false);
            JButton add = button("Add files");
            JButton remove = button("Remove");
            JButton clear = button("Clear");
            add.addActionListener(e -> chooseInputs());
            remove.addActionListener(e -> removeSelectedInputs());
            clear.addActionListener(e -> {
                fileModel.rows.clear();
                fileModel.fireTableDataChanged();
            });
            buttons.add(add);
            buttons.add(remove);
            buttons.add(clear);
            top.add(buttons, BorderLayout.EAST);

            // Saved source folder: "Add files" opens there, "Add all" loads every Excel file in it.
            JPanel sourceRow = new JPanel(new BorderLayout(6, 0));
            sourceRow.setOpaque(false);
            sourceRow.setBorder(new EmptyBorder(8, 0, 0, 0));
            sourceRow.add(new JLabel("Source folder"), BorderLayout.WEST);
            sourceDirField.setEditable(false);
            sourceDirField.setFont(MAIN_FONT);
            sourceRow.add(sourceDirField, BorderLayout.CENTER);
            JPanel sourceButtons = new JPanel(new FlowLayout(FlowLayout.RIGHT, 6, 0));
            sourceButtons.setOpaque(false);
            JButton browseSource = button("Browse");
            browseSource.addActionListener(e -> chooseSourceDir());
            JButton addAll = button("Add all from folder");
            addAll.setToolTipText("Adds every .xlsx file of the source folder");
            addAll.addActionListener(e -> addAllFromSourceDir());
            sourceButtons.add(browseSource);
            sourceButtons.add(addAll);
            sourceRow.add(sourceButtons, BorderLayout.EAST);

            JPanel header = new JPanel(new BorderLayout());
            header.setOpaque(false);
            header.add(top, BorderLayout.NORTH);
            header.add(sourceRow, BorderLayout.SOUTH);
            section.add(header, BorderLayout.NORTH);

            fileTable.setFont(MAIN_FONT);
            fileTable.setRowHeight(26);
            fileTable.setShowVerticalLines(false);
            fileTable.setGridColor(new Color(236, 237, 240));
            fileTable.setFillsViewportHeight(true);
            fileTable.getTableHeader().setFont(SMALL_FONT);
            fileTable.getTableHeader().setReorderingAllowed(false);
            fileTable.getColumnModel().getColumn(0).setPreferredWidth(380);
            fileTable.getColumnModel().getColumn(1).setPreferredWidth(260);
            fileTable.getColumnModel().getColumn(2).setPreferredWidth(70);
            fileTable.getColumnModel().getColumn(3).setPreferredWidth(110);

            DefaultTableCellRenderer textRenderer = new DefaultTableCellRenderer() {
                @Override
                public Component getTableCellRendererComponent(JTable table, Object value, boolean selected,
                                                               boolean focus, int row, int column) {
                    super.getTableCellRendererComponent(table, value, selected, focus, row, column);
                    FileRow fileRow = fileModel.rows.get(row);
                    setBorder(new EmptyBorder(0, 6, 0, 6));
                    setToolTipText(column == 0 ? fileRow.file.getAbsolutePath() : (fileRow.note.isEmpty() ? null : fileRow.note));
                    if (!selected) {
                        boolean missingSheet = column == 1 && fileRow.status != FileStatus.CHECKING
                                && fileRow.rateSheet.startsWith("No ");
                        setForeground(missingSheet ? WARNING : TEXT);
                    }
                    return this;
                }
            };
            for (int c = 0; c < 3; c++) {
                fileTable.getColumnModel().getColumn(c).setCellRenderer(textRenderer);
            }
            fileTable.getColumnModel().getColumn(3).setCellRenderer(new DefaultTableCellRenderer() {
                @Override
                public Component getTableCellRendererComponent(JTable table, Object value, boolean selected,
                                                               boolean focus, int row, int column) {
                    super.getTableCellRendererComponent(table, "", selected, focus, row, column);
                    FileStatus status = (FileStatus) value;
                    setText(status.label);
                    setIcon(new DotIcon(status.color));
                    setIconTextGap(6);
                    setBorder(new EmptyBorder(0, 6, 0, 6));
                    if (!selected) {
                        setForeground(status.color);
                    }
                    FileRow fileRow = fileModel.rows.get(row);
                    setToolTipText(fileRow.note.isEmpty() ? null : fileRow.note);
                    return this;
                }
            });

            JScrollPane scroll = new JScrollPane(fileTable);
            scroll.setBorder(new LineBorder(BORDER));
            scroll.setPreferredSize(new Dimension(100, 130));
            scroll.getViewport().setBackground(Color.WHITE);
            section.add(scroll, BorderLayout.CENTER);

            TransferHandler dropHandler = new TransferHandler() {
                @Override
                public boolean canImport(TransferSupport support) {
                    return support.isDataFlavorSupported(DataFlavor.javaFileListFlavor);
                }

                @Override
                @SuppressWarnings("unchecked")
                public boolean importData(TransferSupport support) {
                    try {
                        List<File> dropped = (List<File>) support.getTransferable().getTransferData(DataFlavor.javaFileListFlavor);
                        addInputs(dropped);
                        return true;
                    } catch (Exception e) {
                        return false;
                    }
                }
            };
            fileTable.setTransferHandler(dropHandler);
            scroll.setTransferHandler(dropHandler);
            return section;
        }

        private JComponent buildSettingsSection() {
            JPanel row = new JPanel(new GridLayout(1, 3, 10, 0));
            row.setOpaque(false);

            JPanel output = card();
            output.setLayout(new BorderLayout(0, 8));
            output.add(sectionLabel("2 · Output folder"), BorderLayout.NORTH);
            targetDirField.setEditable(false);
            targetDirField.setFont(MAIN_FONT);
            JButton browse = button("Browse");
            browse.addActionListener(e -> chooseTarget());
            JPanel outputRow = new JPanel(new BorderLayout(6, 0));
            outputRow.setOpaque(false);
            outputRow.add(targetDirField, BorderLayout.CENTER);
            outputRow.add(browse, BorderLayout.EAST);
            JPanel outputWrap = new JPanel(new BorderLayout());
            outputWrap.setOpaque(false);
            outputWrap.add(outputRow, BorderLayout.NORTH);
            output.add(outputWrap, BorderLayout.CENTER);
            row.add(output);

            JPanel rate = card();
            rate.setLayout(new BorderLayout(0, 8));
            rate.add(sectionLabel("Rate report"), BorderLayout.NORTH);
            JPanel rateFields = new JPanel(new GridBagLayout());
            rateFields.setOpaque(false);
            GridBagConstraints g = new GridBagConstraints();
            g.insets = new Insets(0, 0, 4, 6);
            g.anchor = GridBagConstraints.WEST;
            g.gridx = 0;
            g.gridy = 0;
            rateFields.add(new JLabel("Cliente"), g);
            g.gridy = 1;
            rateFields.add(new JLabel("Proyecto"), g);
            g.gridx = 1;
            g.gridy = 0;
            g.weightx = 1;
            g.fill = GridBagConstraints.HORIZONTAL;
            g.insets = new Insets(0, 0, 4, 0);
            clienteField.setFont(MAIN_FONT);
            proyectoField.setFont(MAIN_FONT);
            rateFields.add(clienteField, g);
            g.gridy = 1;
            rateFields.add(proyectoField, g);
            rate.add(rateFields, BorderLayout.CENTER);
            row.add(rate);

            JPanel month = card();
            month.setLayout(new BorderLayout(0, 8));
            month.add(sectionLabel("Month module"), BorderLayout.NORTH);
            ButtonGroup group = new ButtonGroup();
            group.add(autoMonths);
            group.add(manualMonths);
            autoMonths.setFont(MAIN_FONT);
            manualMonths.setFont(MAIN_FONT);
            autoMonths.addActionListener(e -> updateMonthsMode());
            manualMonths.addActionListener(e -> updateMonthsMode());
            JComponent editor = monthsSpinner.getEditor();
            if (editor instanceof JSpinner.DefaultEditor) {
                ((JSpinner.DefaultEditor) editor).getTextField().setColumns(3);
            }
            JPanel monthsRow = new JPanel(new FlowLayout(FlowLayout.LEFT, 6, 0));
            monthsRow.setOpaque(false);
            monthsRow.add(autoMonths);
            monthsRow.add(manualMonths);
            monthsRow.add(monthsSpinner);
            JPanel monthsBox = new JPanel(new BorderLayout(0, 4));
            monthsBox.setOpaque(false);
            monthsBox.add(monthsRow, BorderLayout.NORTH);
            monthsBox.add(monthsHint, BorderLayout.SOUTH);
            month.add(monthsBox, BorderLayout.CENTER);
            row.add(month);

            return row;
        }

        private JComponent buildRunBar() {
            JPanel bar = card();
            bar.setLayout(new BorderLayout(12, 4));
            runBtn.addActionListener(e -> runAll());
            bar.add(runBtn, BorderLayout.WEST);

            JPanel middle = new JPanel(new BorderLayout(0, 6));
            middle.setOpaque(false);
            middle.add(progress, BorderLayout.NORTH);
            JPanel statusRow = new JPanel(new BorderLayout());
            statusRow.setOpaque(false);
            statusRow.add(runStatus, BorderLayout.WEST);
            validation.setFont(SMALL_FONT);
            validation.setForeground(DANGER);
            statusRow.add(validation, BorderLayout.CENTER);
            validation.setHorizontalAlignment(SwingConstants.CENTER);
            middle.add(statusRow, BorderLayout.SOUTH);
            JPanel middleWrap = new JPanel(new GridBagLayout());
            middleWrap.setOpaque(false);
            GridBagConstraints g = new GridBagConstraints();
            g.weightx = 1;
            g.fill = GridBagConstraints.HORIZONTAL;
            middleWrap.add(middle, g);
            bar.add(middleWrap, BorderLayout.CENTER);

            openOutputBtn.setVisible(false);
            openOutputBtn.addActionListener(e -> openFile(this, lastMainOutputFolder));
            bar.add(openOutputBtn, BorderLayout.EAST);
            return bar;
        }

        private JComponent buildResultsSection() {
            JPanel section = new JPanel(new BorderLayout(0, 6));
            section.setOpaque(false);
            section.add(sectionLabel("3 · Results"), BorderLayout.NORTH);
            JPanel cards = new JPanel(new GridLayout(1, 3, 10, 0));
            cards.setOpaque(false);
            for (ModuleCard card : modules) {
                cards.add(card);
            }
            section.add(cards, BorderLayout.CENTER);
            return section;
        }

        private JComponent buildLogSection() {
            JPanel section = card();
            section.setLayout(new BorderLayout(0, 6));

            JPanel top = new JPanel(new BorderLayout());
            top.setOpaque(false);
            top.add(sectionLabel("Log"), BorderLayout.WEST);
            JPanel filters = new JPanel(new FlowLayout(FlowLayout.RIGHT, 4, 0));
            filters.setOpaque(false);
            ButtonGroup group = new ButtonGroup();
            for (JToggleButton filter : new JToggleButton[]{logAll, logWarnings, logTeams}) {
                filter.setFont(SMALL_FONT);
                filter.setFocusPainted(false);
                filter.addActionListener(e -> renderLog());
                group.add(filter);
                filters.add(filter);
            }
            logAll.setSelected(true);
            top.add(filters, BorderLayout.EAST);
            section.add(top, BorderLayout.NORTH);

            logPane.setEditable(false);
            logPane.setFont(new Font("Consolas", Font.PLAIN, 12));
            logPane.setBackground(new Color(250, 250, 251));
            JScrollPane scroll = new JScrollPane(logPane);
            scroll.setBorder(new LineBorder(BORDER));
            scroll.setPreferredSize(new Dimension(100, 180));
            section.add(scroll, BorderLayout.CENTER);
            return section;
        }

        // ------------------------------------------------------------ input files

        private void chooseInputs() {
            String start = sourceDirField.getText().isEmpty() ? null : sourceDirField.getText();
            JFileChooser chooser = new JFileChooser(start);
            chooser.setMultiSelectionEnabled(true);
            chooser.setFileFilter(new FileNameExtensionFilter("Excel files", "xlsx", "xls"));
            if (chooser.showOpenDialog(this) == JFileChooser.APPROVE_OPTION) {
                File[] selected = chooser.getSelectedFiles();
                if (sourceDirField.getText().isEmpty() && selected.length > 0 && selected[0].getParentFile() != null) {
                    setSourceDir(selected[0].getParentFile().getAbsolutePath());
                    saveState();
                }
                addInputs(java.util.Arrays.asList(selected));
            }
        }

        private void chooseSourceDir() {
            JFileChooser chooser = new JFileChooser(sourceDirField.getText().isEmpty() ? null : sourceDirField.getText());
            chooser.setFileSelectionMode(JFileChooser.DIRECTORIES_ONLY);
            if (chooser.showOpenDialog(this) == JFileChooser.APPROVE_OPTION) {
                setSourceDir(chooser.getSelectedFile().getAbsolutePath());
                saveState();
            }
        }

        private void addAllFromSourceDir() {
            File dir = new File(sourceDirField.getText());
            if (sourceDirField.getText().isEmpty() || !dir.isDirectory()) {
                validation.setText("Choose a source folder first.");
                return;
            }
            File[] files = dir.listFiles();
            if (files == null) {
                return;
            }
            java.util.Arrays.sort(files);
            int before = fileModel.rows.size();
            addInputs(java.util.Arrays.asList(files));
            if (fileModel.rows.size() == before) {
                validation.setText("No new Excel file in " + dir.getName() + ".");
            }
        }

        /** Shows the end of the path (the folder name) and the full path as tooltip. */
        private void setSourceDir(String path) {
            sourceDirField.setText(path);
            sourceDirField.setToolTipText(path.isEmpty() ? null : path);
            SwingUtilities.invokeLater(() -> sourceDirField.setCaretPosition(sourceDirField.getText().length()));
        }

        private void addInputs(List<File> files) {
            List<FileRow> added = new ArrayList<>();
            for (File file : files) {
                String name = file.getName().toLowerCase(Locale.ROOT);
                boolean excel = name.endsWith(".xlsx") || name.endsWith(".xls");
                if (file.isFile() && excel && !name.startsWith("~$") && !fileModel.contains(file)) {
                    FileRow row = new FileRow(file);
                    fileModel.rows.add(row);
                    added.add(row);
                }
            }
            if (added.isEmpty()) {
                return;
            }
            fileModel.fireTableDataChanged();
            validation.setText(" ");
            new Thread(() -> {
                for (FileRow row : added) {
                    UnifiedExecutionService.FileCheck check = UnifiedExecutionService.checkFile(row.file);
                    SwingUtilities.invokeLater(() -> {
                        applyCheck(row, check);
                        fileModel.fireTableDataChanged();
                    });
                }
            }, "file-check").start();
        }

        private static void applyCheck(FileRow row, UnifiedExecutionService.FileCheck check) {
            if (check.error != null) {
                row.status = FileStatus.ERROR;
                row.rateSheet = "";
                row.months = "";
                row.note = check.error;
                return;
            }
            row.rateSheet = check.rateSheet != null ? check.rateSheet : "No Ajustes sheet";
            row.months = String.valueOf(check.facturacionSheets);
            List<String> notes = new ArrayList<>();
            if (check.rateSheet == null) {
                notes.add("Rate module: no sheet after 'Ajustes'");
            }
            if (check.facturacionSheets == 0) {
                notes.add("ExtCode/Month modules: no Facturación sheet");
            }
            row.status = notes.isEmpty() ? FileStatus.READY : FileStatus.CHECK;
            row.note = String.join("; ", notes);
        }

        private void removeSelectedInputs() {
            int[] selected = fileTable.getSelectedRows();
            for (int i = selected.length - 1; i >= 0; i--) {
                fileModel.rows.remove(fileTable.convertRowIndexToModel(selected[i]));
            }
            fileModel.fireTableDataChanged();
        }

        // ------------------------------------------------------------ settings

        private void chooseTarget() {
            JFileChooser chooser = new JFileChooser(targetDirField.getText().isEmpty() ? null : targetDirField.getText());
            chooser.setFileSelectionMode(JFileChooser.DIRECTORIES_ONLY);
            if (chooser.showSaveDialog(this) == JFileChooser.APPROVE_OPTION) {
                setTargetDir(chooser.getSelectedFile().getAbsolutePath());
                validation.setText(" ");
                saveState();
            }
        }

        /** Shows the end of the path (the folder name) and the full path as tooltip. */
        private void setTargetDir(String path) {
            targetDirField.setText(path);
            targetDirField.setToolTipText(path.isEmpty() ? null : path);
            // After layout, so the field scrolls to the end of the path.
            SwingUtilities.invokeLater(() -> targetDirField.setCaretPosition(targetDirField.getText().length()));
        }

        private void updateMonthsMode() {
            boolean manual = manualMonths.isSelected();
            monthsSpinner.setEnabled(manual);
            monthsHint.setText(manual ? "Same number of months for every file" : "Detected from the Facturación sheets of each file");
        }

        private void saveState() {
            prefs.put("lastPath", targetDirField.getText());
            prefs.put("sourceDir", sourceDirField.getText());
            prefs.putInt("lastMonths", (Integer) monthsSpinner.getValue());
            prefs.putBoolean("useManual", manualMonths.isSelected());
            prefs.put("cliente", clienteField.getText().trim());
            prefs.put("proyecto", proyectoField.getText().trim());
            try {
                prefs.flush();
            } catch (Exception e) {
                e.printStackTrace();
            }
        }

        private void loadState() {
            setTargetDir(prefs.get("lastPath", ""));
            setSourceDir(prefs.get("sourceDir", ""));
            clienteField.setText(prefs.get("cliente", ""));
            proyectoField.setText(prefs.get("proyecto", ""));
            monthsSpinner.setValue(prefs.getInt("lastMonths", 3));
            boolean manual = prefs.getBoolean("useManual", false);
            manualMonths.setSelected(manual);
            autoMonths.setSelected(!manual);
            updateMonthsMode();
        }

        private void refreshRatesInfo() {
            new Thread(() -> {
                String text;
                try (InputStream is = SettingsFile.open()) {
                    ReferenceData data = new ReferenceData();
                    data.load(is);
                    text = SettingsFile.NAME + " · " + data.getAllGroups().size() + " groups · "
                            + data.getEmployeeNames().size() + " employees";
                } catch (Exception e) {
                    text = SettingsFile.NAME + " can't be read";
                }
                String finalText = text;
                SwingUtilities.invokeLater(() -> {
                    ratesInfo.setText(finalText);
                    ratesInfo.setToolTipText(SettingsFile.describeSource());
                });
            }, "rates-info").start();
        }

        // ------------------------------------------------------------ run

        private void runAll() {
            validation.setText(" ");
            if (fileModel.rows.isEmpty()) {
                validation.setText("Add at least one input file.");
                return;
            }
            File targetDir = new File(targetDirField.getText());
            if (targetDirField.getText().isEmpty() || !targetDir.isDirectory()) {
                validation.setText("Choose an existing output folder.");
                return;
            }
            saveState();

            int months = (Integer) monthsSpinner.getValue();
            boolean useManual = manualMonths.isSelected();
            String cliente = clienteField.getText().trim();
            String proyecto = proyectoField.getText().trim();
            List<File> inputs = fileModel.files();

            runBtn.setEnabled(false);
            runBtn.setText("Running…");
            openOutputBtn.setVisible(false);
            logEntries.clear();
            renderLog();
            for (ModuleCard card : modules) {
                card.reset();
            }
            currentModule = -1;
            progress.set(0, ACCENT);
            runStatus.setText("Starting…");
            runStartNanos = System.nanoTime();

            UnifiedExecutionService service = new UnifiedExecutionService();
            UnifiedExecutionService.Listener listener = new UnifiedExecutionService.Listener() {
                @Override
                public void log(String message) {
                    SwingUtilities.invokeLater(() -> addLog(message));
                }

                @Override
                public void setProgress(int value, String barLabel, String detail) {
                    SwingUtilities.invokeLater(() -> onProgress(value));
                }

                @Override
                public java.util.Map<String, String> chooseGroupIds(List<GroupAssigner.GroupQuestion> questions) {
                    return askGroupIds(questions);
                }

                @Override
                public boolean askMissingExt(List<invoicing.Helper.ExtSettings.ExtMapping> missing) {
                    return ExtDialogs.prompt(DashboardPanel.this).askMissing(missing);
                }

                @Override
                public void moduleCheck(String module, boolean ok, String message) {
                    SwingUtilities.invokeLater(() -> {
                        ModuleCard card = moduleByName(module);
                        if (card != null) {
                            card.checked(ok, message);
                        }
                    });
                }

                @Override
                public void moduleFinished(String module, boolean success, String summary, File output) {
                    SwingUtilities.invokeLater(() -> {
                        ModuleCard card = moduleByName(module);
                        if (card != null) {
                            card.finished(success, summary, output);
                        }
                    });
                }
            };

            new Thread(() -> {
                File mainOutputFolder = null;
                try {
                    mainOutputFolder = service.runUnified(targetDir, inputs, months, useManual, cliente, proyecto, listener);
                } catch (Exception e) {
                    listener.log("! Run failed: " + e.getMessage());
                }
                File result = mainOutputFolder;
                SwingUtilities.invokeLater(() -> onRunFinished(result));
            }, "unified-run").start();
        }

        private ModuleCard moduleByName(String name) {
            switch (name) {
                case "Rate":
                    return modules[0];
                case "ExtCode":
                    return modules[1];
                case "Month":
                    return modules[2];
                default:
                    return null;
            }
        }

        private void onProgress(int value) {
            currentModule = value < modules.length ? value : -1;
            progress.set(value / (double) modules.length, ACCENT);
            if (currentModule >= 0) {
                modules[currentModule].running();
                runStatus.setText("Running " + modules[currentModule].title.getText() + " (" + (value + 1) + " of 3)…");
            }
        }

        private void onRunFinished(File mainOutputFolder) {
            runBtn.setEnabled(true);
            runBtn.setText("Run all");
            long seconds = Math.round((System.nanoTime() - runStartNanos) / 1e9);
            int warnings = 0;
            boolean failed = false;
            for (ModuleCard card : modules) {
                warnings += card.warnings;
                if (card.summary.getText().equals("Running…") || card.summary.getText().equals("Waiting")) {
                    card.finished(false, "Didn't finish; see the log", null);
                }
                failed |= card.summary.getForeground() == DANGER;
            }
            progress.set(1, failed ? DANGER : (warnings > 0 ? WARNING : SUCCESS));
            runStatus.setText((failed ? "Finished with errors" : "Completed") + " in " + seconds + " s"
                    + (warnings > 0 ? " · " + warnings + " warning(s)" : ""));
            if (mainOutputFolder != null) {
                lastMainOutputFolder = mainOutputFolder;
                openOutputBtn.setVisible(true);
                openOutputBtn.setToolTipText(mainOutputFolder.getAbsolutePath());
            }
            refreshRatesInfo();
        }

        // ------------------------------------------------------------ log

        private void addLog(String message) {
            if (message == null) {
                return;
            }
            for (String line : message.split("\\R", -1)) {
                if (line.trim().isEmpty()) {
                    continue;
                }
                LogKind kind = classify(line);
                logEntries.add(new LogEntry(line, kind));
                if (kind == LogKind.WARNING && currentModule >= 0) {
                    modules[currentModule].addWarning();
                }
                if (shown(kind)) {
                    appendLog(line, kind);
                }
            }
            updateFilterCounts();
        }

        private boolean shown(LogKind kind) {
            if (logWarnings.isSelected()) {
                return kind == LogKind.WARNING;
            }
            if (logTeams.isSelected()) {
                return kind == LogKind.TEAMS;
            }
            return true;
        }

        private void renderLog() {
            logPane.setText("");
            for (LogEntry entry : logEntries) {
                if (shown(entry.kind)) {
                    appendLog(entry.text, entry.kind);
                }
            }
            updateFilterCounts();
        }

        private void updateFilterCounts() {
            int warnings = 0;
            int teams = 0;
            for (LogEntry entry : logEntries) {
                if (entry.kind == LogKind.WARNING) {
                    warnings++;
                } else if (entry.kind == LogKind.TEAMS) {
                    teams++;
                }
            }
            logWarnings.setText("Warnings (" + warnings + ")");
            logTeams.setText("Teams changes (" + teams + ")");
        }

        private void appendLog(String line, LogKind kind) {
            SimpleAttributeSet style = new SimpleAttributeSet();
            switch (kind) {
                case WARNING:
                    StyleConstants.setForeground(style, WARNING);
                    break;
                case SUCCESS:
                    StyleConstants.setForeground(style, SUCCESS);
                    break;
                case TEAMS:
                    StyleConstants.setForeground(style, ACCENT);
                    break;
                default:
                    StyleConstants.setForeground(style, TEXT);
            }
            StyledDocument doc = logPane.getStyledDocument();
            try {
                doc.insertString(doc.getLength(), line + "\n", style);
            } catch (BadLocationException ignored) {
                // cannot happen when appending at the end
            }
            logPane.setCaretPosition(doc.getLength());
        }

        // ------------------------------------------------------------ Group ID page

        /**
         * Shows one page with every employee whose Group ID can't be decided automatically, one combobox each,
         * and a Save button. Called from the processing thread; the dialog runs on the Swing thread.
         *
         * @return employee number → chosen Group ID (employees left on "Choose…" are not included)
         */
        private java.util.Map<String, String> askGroupIds(List<GroupAssigner.GroupQuestion> questions) {
            java.util.Map<String, String> result = new java.util.LinkedHashMap<>();
            Runnable dialog = () -> {
                java.util.Map<String, JComboBox<String>> combos = new java.util.LinkedHashMap<>();
                JLabel pending = mutedLabel(" ");
                JPanel content = buildGroupIdPage(questions, combos, pending);

                Window owner = SwingUtilities.getWindowAncestor(this);
                JDialog d = new JDialog(owner, "Group IDs to confirm", Dialog.ModalityType.APPLICATION_MODAL);
                JButton save = primaryButton("Save");
                JButton skip = button("Skip");
                boolean[] saved = {false};
                save.addActionListener(e -> {
                    saved[0] = true;
                    d.dispose();
                });
                skip.addActionListener(e -> d.dispose());

                JPanel buttons = new JPanel(new BorderLayout());
                buttons.setOpaque(false);
                buttons.setBorder(new EmptyBorder(10, 0, 0, 0));
                buttons.add(pending, BorderLayout.WEST);
                JPanel right = new JPanel(new FlowLayout(FlowLayout.RIGHT, 8, 0));
                right.setOpaque(false);
                right.add(skip);
                right.add(save);
                buttons.add(right, BorderLayout.EAST);
                content.add(buttons, BorderLayout.SOUTH);

                d.setContentPane(content);
                d.getRootPane().setDefaultButton(save);
                d.pack();
                d.setSize(Math.max(d.getWidth(), 760), Math.min(d.getHeight(), 640));
                d.setLocationRelativeTo(owner);
                d.setVisible(true);

                if (saved[0]) {
                    for (java.util.Map.Entry<String, JComboBox<String>> entry : combos.entrySet()) {
                        if (entry.getValue().getSelectedIndex() > 0) {
                            result.put(entry.getKey(), (String) entry.getValue().getSelectedItem());
                        }
                    }
                }
            };

            try {
                if (SwingUtilities.isEventDispatchThread()) {
                    dialog.run();
                } else {
                    SwingUtilities.invokeAndWait(dialog);
                }
            } catch (Exception e) {
                SwingUtilities.invokeLater(() -> addLog("! Could not show the Group ID page: " + e.getMessage()));
            }
            return result;
        }
    }

    static final String CHOOSE = "Choose…";

    /**
     * The content of the Group ID page: one row per employee with a combobox of the groups having the invoiced rate
     * (all groups when none has it). Fills {@code combos} (employee number → combobox); {@code pending} shows how many
     * employees still have no group.
     */
    static JPanel buildGroupIdPage(List<GroupAssigner.GroupQuestion> questions,
                                   java.util.Map<String, JComboBox<String>> combos, JLabel pending) {
        JPanel content = new JPanel(new BorderLayout(0, 10));
        content.setBorder(new EmptyBorder(14, 16, 14, 16));
        content.setBackground(Color.WHITE);

        JLabel intro = new JLabel("<html>" + questions.size() + (questions.size() == 1 ? " employee needs" : " employees need")
                + " a Group ID. The choices are saved in the Teams sheet of Settings.xlsx.<br>"
                + "Each list shows the groups with the employee's invoiced rate.</html>");
        intro.setFont(MAIN_FONT);
        content.add(intro, BorderLayout.NORTH);

        JPanel grid = new JPanel(new GridBagLayout());
        grid.setBackground(Color.WHITE);
        GridBagConstraints g = new GridBagConstraints();
        g.insets = new Insets(4, 6, 4, 6);
        g.anchor = GridBagConstraints.WEST;
        g.gridy = 0;
        String[] headers = {"Employee", "Number", "Situation", "Invoiced rate", "Group ID"};
        for (int c = 0; c < headers.length; c++) {
            g.gridx = c;
            grid.add(mutedLabel(headers[c]), g);
        }

        Runnable updatePending = () -> {
            int missing = 0;
            for (JComboBox<String> combo : combos.values()) {
                if (combo.getSelectedIndex() <= 0) {
                    missing++;
                }
            }
            pending.setForeground(missing > 0 ? WARNING : SUCCESS);
            pending.setText(missing > 0
                    ? missing + " without a group: they won't be saved"
                    : "All employees have a group");
        };

        for (GroupAssigner.GroupQuestion q : questions) {
            g.gridy++;
            g.gridx = 0;
            g.weightx = 0;
            g.fill = GridBagConstraints.NONE;
            JLabel name = new JLabel(q.employeeName);
            name.setFont(BOLD_FONT);
            grid.add(name, g);

            g.gridx = 1;
            grid.add(new JLabel(q.employeeNumber), g);

            g.gridx = 2;
            JLabel situation = new JLabel(q.currentGroup == null ? "New employee" : "Was " + q.currentGroup);
            situation.setForeground(q.currentGroup == null ? ACCENT : WARNING);
            grid.add(situation, g);

            g.gridx = 3;
            grid.add(new JLabel(q.rate.toPlainString() + " €"), g);

            List<String> options = new ArrayList<>();
            options.add(CHOOSE);
            options.addAll(q.suggestedGroups.isEmpty() ? q.allGroups : q.suggestedGroups);
            JComboBox<String> combo = new JComboBox<>(options.toArray(new String[0]));
            combo.setFont(MAIN_FONT);
            combo.setPrototypeDisplayValue("APP-DCBA-13 (all groups)");
            if (q.suggestedGroups.isEmpty()) {
                combo.setToolTipText("No group has a rate of " + q.rate.toPlainString() + " €; all groups are listed");
            }
            combo.addActionListener(e -> updatePending.run());
            combos.put(q.employeeNumber, combo);
            g.gridx = 4;
            g.weightx = 1;
            g.fill = GridBagConstraints.HORIZONTAL;
            grid.add(combo, g);
        }
        g.gridy++;
        g.weighty = 1;
        grid.add(Box.createVerticalGlue(), g);
        updatePending.run();

        JScrollPane scroll = new JScrollPane(grid);
        scroll.setBorder(new LineBorder(BORDER));
        scroll.getVerticalScrollBar().setUnitIncrement(16);
        content.add(scroll, BorderLayout.CENTER);
        return content;
    }

    /** One-pixel line under the header. */
    static final class MatteBorderBottom implements Border {
        @Override
        public void paintBorder(Component c, Graphics g, int x, int y, int width, int height) {
            g.setColor(BORDER);
            g.fillRect(x, y + height - 1, width, 1);
        }

        @Override
        public Insets getBorderInsets(Component c) {
            return new Insets(0, 0, 1, 0);
        }

        @Override
        public boolean isBorderOpaque() {
            return true;
        }
    }
}
