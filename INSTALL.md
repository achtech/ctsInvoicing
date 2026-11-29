# Installing Italy Invoice on Windows

Italy Invoice installs like any other Windows program. It comes with its own Java, so nothing else needs to be installed, and it doesn't need administrator rights.

## 1. Download the setup file

Download **Italy-Invoice-Setup.exe** from this link, which always gives the newest version:

https://github.com/achtech/ctsInvoicing/releases/latest/download/Italy-Invoice-Setup.exe

You can share that link with anyone. No GitHub account is needed. All versions are listed on the [Releases page](https://github.com/achtech/ctsInvoicing/releases).

## 2. Install

1. Double-click **Italy-Invoice-Setup.exe**.
2. If Windows shows "Windows protected your PC", click **More info**, then **Run anyway**. This appears because the setup file isn't signed.
3. Keep the suggested folder (or choose another), tick **Create desktop shortcut**, and click **Install**.

The app now appears in the Start menu under **Italy Invoice**, and on the Desktop.

## 3. First start: choose the settings folder

The first time Italy Invoice opens, it asks where to keep **Settings.xlsx** (rates, teams, projects, saved EXT, management FTE and bank holidays).

- **To share settings with colleagues**, click **Choose a folder…** and pick a folder that is synced for everyone, such as a OneDrive or SharePoint folder. If that folder already has a Settings.xlsx, the app uses it as is; otherwise it puts a starting copy there.
- **To keep them on this laptop only**, click **Use …\Documents\Italy Invoice**.

You can change the folder at any time with **Settings folder** at the top of the window. **Open Settings.xlsx** opens the file in use.

## Updating

Download the setup file from the same link and run it. It replaces the installed version, and your settings folder and Settings.xlsx are kept.

## Uninstalling

Open **Settings > Apps > Installed apps**, find **Italy Invoice**, and click **Uninstall**. Your Settings.xlsx stays in its folder.

---

## Building the setup file yourself (developers)

The GitHub Actions workflow builds it on every push to `main` and publishes it as a release (pull requests get it as a run artifact only). To build it on a Windows machine instead:

1. Install JDK 17 or newer (for example Temurin 21) and make sure `jpackage` is on the PATH.
2. Install [WiX Toolset 3](https://github.com/wixtoolset/wix3/releases) (with JDK 24 or newer, WiX 4 or 5 also works) and add its `bin` folder to the PATH.
3. Run `mvn clean package -Pinstaller` in the project folder. The setup file is written to `target\installer\`.

Without `-Pinstaller`, `mvn clean package` still builds only `target\InvoicingTool.jar`, as before.
