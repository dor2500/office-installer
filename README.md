# Office Installer

Choose a Microsoft Office version, the apps and the languages you want, and install it. Covers Office 2007 to 2024 and Microsoft 365, in one PowerShell window with nothing to set up first.

<picture>
  <source media="(prefers-color-scheme: light)" srcset="docs/screenshots/apps-light.png">
  <img alt="Office Installer with Office 2024 selected and Word, Excel, PowerPoint, Outlook and OneNote turned on" src="docs/screenshots/apps-dark.png">
</picture>

## Run it

Open **PowerShell as administrator** and paste:

```powershell
irm https://raw.githubusercontent.com/dor2500/office-installer/main/install.ps1 | iex
```

You need your own Office license or product key. This tool runs Microsoft's setup; it does not activate Office. The **Activate with my license** button opens Microsoft's activation guide.

## What you can choose

**Apps.** Each tile lights up in the app's colour when it will be installed. Only apps that ship with the chosen edition are shown, so Publisher does not appear for Office 2024, for example. Visio and Project can be added, and the list matches your license type (volume or retail).

**Languages.** 30 languages plus "match Windows", with search. Pick which one Office opens in.

![Languages page with Hebrew and English selected](docs/screenshots/languages.png)

**Options.** Silent install, removing older MSI versions, automatic updates, proofing tools, product key, and a folder for offline installation.

![Options page](docs/screenshots/options.png)

**Configuration file.** See, copy or save the exact XML that Microsoft's setup receives.

![Configuration file page](docs/screenshots/configuration-file.png)

The panel on the right always shows what is about to be installed. If something is missing, it says what, and the install button waits. The window follows your Windows light or dark theme.

![Installation in progress with the log open](docs/screenshots/installing.png)

## Hebrew and English

The window opens in Hebrew when Windows is in Hebrew, and in English otherwise. Switch at any time with the button at the top of the summary panel; your choices stay as they were.

<picture>
  <source media="(prefers-color-scheme: light)" srcset="docs/screenshots/hebrew-light.png">
  <img alt="The same window in Hebrew, laid out right to left" src="docs/screenshots/hebrew-dark.png">
</picture>

## Where the files come from

| Version | Source |
| --- | --- |
| Microsoft 365, 2024, 2021, 2019, 2016 | Downloaded from Microsoft with the current Office Deployment Tool |
| 2013 | Downloaded from Microsoft with the separate Office 2013 tool |
| 2010 | Your own disc, ISO or folder. Service Pack 2 is downloaded from Microsoft and added |
| 2007 | Your own disc, ISO or folder |

Microsoft [no longer offers Office 2007 and 2010 for download](https://support.microsoft.com/office/install-office-2010-1b8f3c9b-bdd2-4a4f-8c88-aa756546529d), so those need a copy you already have. The installer looks for it by itself on discs, USB drives, and in Downloads, Desktop and Documents, and opens ISO files for you.

![Office 2010 with the user's own copy found automatically](docs/screenshots/office-2010.png)

Programs downloaded from Microsoft are checked for a valid Microsoft signature before they run.

Versions marked "Support ended" no longer get security updates.

## Project structure

- `install.ps1`: the single file that `irm ... | iex` runs. Built, do not edit by hand
- `build.ps1`: bundles `src/` into `install.ps1`
- `src/OfficeCatalog.ps1`: versions, editions, apps, add-ons, channels and languages
- `src/ConfigGenerator.ps1`: writes `configuration.xml` (2013 and later) and `config.xml` (2007 and 2010)
- `src/DeploymentEngine.ps1`: downloads, checks and runs Microsoft's setup
- `src/Strings.ps1`: the Hebrew texts, keyed by the English ones
- `src/MainWindow.xaml`, `src/GuiController.ps1`: the window and its behaviour
- `docs/capture-screenshots.ps1`: regenerates the pictures on this page

## Build and test

```powershell
.\build.ps1
powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File .\tests\OfficeInstaller.Tests.ps1
powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File .\tests\Gui.Tests.ps1
powershell.exe -NoProfile -ExecutionPolicy Bypass -STA -File .\tests\Legacy.Tests.ps1
```

The tests never install Office. `Gui.Tests.ps1` drives the real window, and `Legacy.Tests.ps1` runs the 2007/2010 path against a stand-in `setup.exe` inside a real ISO.
