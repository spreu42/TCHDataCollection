# 😸 Installation & Setup Guide 🐾

This guide explains how to install **TCH Data Collection** and configure iShelters credentials.

---

## 🧰 Requirements 🐱

- **Google Chrome** (installed on the computer)
- **Java 25 & Maven**: Only needed for developers building from source; Java 25 is bundled automatically in the Windows installer.

---

## 🔑 Step 1: Set Permanent Environment Variables (One-Time Setup) 🐈

The app reads your iShelters login from environment variables and never stores passwords in spreadsheets or code. **You only need to do this once per computer unless your iShelters credentials change.**

- **Production / Desktop Launcher variables**:
  - `USER_PROD` — your iShelters username/email
  - `PASS_PROD` — your iShelters password
- *(Optional, for Demo/Dev testing only: `TCH_USER` and `TCH_PASSWORD`)*

### Windows (PC)

1. Press the **Windows** key, type **Environment Variables**, and open **Edit the system environment variables** (or **Edit environment variables for your account**).
2. Click **Environment Variables...**.
3. Under **User variables**, click **New...**:
   - Variable name: `USER_PROD`
   - Variable value: your iShelters username/email
   - Click **OK**.
4. Click **New...** again:
   - Variable name: `PASS_PROD`
   - Variable value: your iShelters password
   - Click **OK**.
5. Click **OK** to close the Environment Variables window, then restart any open terminals or the **TCH Data Collection** app so it picks up the new values.

*(This is permanent on your Windows account and only needs to be repeated if your credentials change.)*

### macOS (Mac)

1. Open **Terminal** (`Applications → Utilities → Terminal`).
2. Add the variables permanently to your shell profile (`~/.zshrc` on modern macOS):
   ```zsh
   echo 'export USER_PROD="your_ishelters_username"' >> ~/.zshrc
   echo 'export PASS_PROD="your_ishelters_password"' >> ~/.zshrc
   source ~/.zshrc
   ```
   *(If you use Bash instead of Zsh, add those two `export` lines to `~/.bash_profile` and run `source ~/.bash_profile`.)*
3. If launching a GUI/IDE app on Mac (such as IntelliJ or VS Code), fully quit (`Cmd+Q`) and reopen it—or launch it from Terminal—if it does not immediately see the new environment variables.

*(This is permanent on your Mac user account and only needs to be repeated if your credentials change.)*

---

## 💻 Step 2: Install on a Shelter PC 🐈‍⬛

1. Unzip `TCH-Data-Collection-Installer.zip` (or open `target\dist\TCH-Data-Collection-Installer`).
2. Close **TCH Data Collection** if it is currently running.
3. Double-click **`Install-TCH.bat`**.
4. Once installed, double-click the **TCH Data Collection** shortcut on your Desktop.

---

## 📊 Step 3: Using the Workbooks 😻

1. Open the **TCH Workbooks** folder on your Desktop (`DCWorkbook.xlsx`, `TNRWorkbook.xlsx`, `Weigh-Day.xlsx`).
2. Enter your data, **save**, and **close Excel**.
3. Open **TCH Data Collection** and click the matching button (**Run DC Workbook**, **Run TNR Workbook**, **Run Weigh Day**, or **Enter weigh day results to iShelters**).
4. Wait for **"All Done!"** before closing Chrome.
5. To reset any workbook to a fresh blank copy, click **Get Fresh Blank Workbook...** in the launcher (your previous copy is archived in `TCH Workbooks\Archive`).
