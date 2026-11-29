package invoicing.view;

import invoicing.Helper.SettingsFile;

import javax.swing.*;
import java.awt.*;
import java.io.File;
import java.io.IOException;

/**
 * Lets the user pick the folder that holds the shared Settings.xlsx, for example a OneDrive or SharePoint
 * folder synced on every laptop. Shown on the first start of the installed app and from the dashboard.
 */
public final class SettingsFolderDialog {

    private SettingsFolderDialog() {
    }

    /** First start of the installed app: asks for the folder once. Cancelling keeps the suggested folder. */
    public static void askOnFirstStart() {
        if (!SettingsFile.isInstalledApp() || SettingsFile.configuredFolder() != null) {
            return;
        }
        File suggested = SettingsFile.defaultFolder();
        int answer = JOptionPane.showOptionDialog(null,
                "<html><body style='width:380px'>Where should Italy Invoice keep <b>Settings.xlsx</b>?<br><br>"
                        + "To share rates, teams and projects with colleagues, choose a folder that is synced "
                        + "for everyone, such as a OneDrive or SharePoint folder. If that folder already has a "
                        + "Settings.xlsx, it is used as is; otherwise a starting copy is put there.<br><br>"
                        + "You can change this later with <b>Settings folder</b> at the top of the window.</body></html>",
                "Italy Invoice: settings folder", JOptionPane.DEFAULT_OPTION, JOptionPane.QUESTION_MESSAGE, null,
                new Object[]{"Choose a folder…", "Use " + suggested.getAbsolutePath()}, "Choose a folder…");
        File folder = answer == 0 ? pickFolder(null, suggested) : null;
        apply(null, folder != null ? folder : suggested);
    }

    /** From the dashboard: picks another folder. Returns true when the folder changed. */
    public static boolean change(Component parent) {
        File current = SettingsFile.configuredFolder();
        File folder = pickFolder(parent, current != null ? current : SettingsFile.editableFile().getParentFile());
        return folder != null && apply(parent, folder);
    }

    private static File pickFolder(Component parent, File start) {
        JFileChooser chooser = new JFileChooser();
        chooser.setDialogTitle("Folder for Settings.xlsx");
        chooser.setFileSelectionMode(JFileChooser.DIRECTORIES_ONLY);
        chooser.setAcceptAllFileFilterUsed(false);
        if (start != null) {
            File existing = start;
            while (existing != null && !existing.isDirectory()) {
                existing = existing.getParentFile();
            }
            if (existing != null) chooser.setCurrentDirectory(existing);
        }
        return chooser.showDialog(parent, "Use this folder") == JFileChooser.APPROVE_OPTION
                ? chooser.getSelectedFile() : null;
    }

    private static boolean apply(Component parent, File folder) {
        try {
            File file = SettingsFile.useFolder(folder);
            JOptionPane.showMessageDialog(parent, "Settings are now read from and saved to:\n" + file.getAbsolutePath(),
                    SettingsFile.NAME, JOptionPane.INFORMATION_MESSAGE);
            return true;
        } catch (IOException e) {
            JOptionPane.showMessageDialog(parent, "Unable to use " + folder.getAbsolutePath() + ":\n" + e.getMessage(),
                    SettingsFile.NAME, JOptionPane.ERROR_MESSAGE);
            return false;
        }
    }
}
