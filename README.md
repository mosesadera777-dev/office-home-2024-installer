# Office Home 2024 Installer

**Installs Microsoft Office Home 2024 on Windows 11 with a double-click, and explains every problem in plain English.**

Microsoft's normal installer can stop with messages like *"Command not supported … we weren't able to download a required file"*, which don't say what is really wrong. This PowerShell script uses Microsoft's own [Office Deployment Tool](https://www.microsoft.com/en-us/download/details.aspx?id=49117) instead. It checks the PC first, saves all files before it installs anything, and checks after every step that the step really worked.

You get Word, Excel, PowerPoint and OneNote (64-bit, English). The script doesn't activate Office. You do that afterwards with your own license.

## How to use it

1. On this page, click **Code > Download ZIP**.
2. Right-click the downloaded ZIP and choose **Extract All**, then **Extract**.
3. In the new folder, double-click **START HERE - Install Office**.
4. If Windows warns you, click **Run**, or **More info > Run anyway**. Then click **Yes**.
5. Follow the window. The download is about 3.6 GB.
6. Open Word and activate Office with your own license.

You need Windows 11 Home or Pro, an internet connection and about 10 GB of free space. You can run it again at any time: files that are complete aren't downloaded again.

## What it does

| Step | What happens |
| --- | --- |
| 1. Check the PC | Windows version, clock, free space, internet, Windows services, pending restarts, other running installers and the country setting |
| 2. Look for saved files | Complete files from an earlier run or a USB drive are used again |
| 3. Get the files | Downloads Microsoft's `setup.exe` and checks Microsoft's signature on it, then saves all Office files and checks every one |
| 4. Remove old Office versions | Only after you say yes |
| 5. Install | Installs from the saved files, then checks that Word, Excel and PowerPoint are really there |

## What makes it reliable

- **Downloads continue** where they stopped, and damaged files are fetched again.
- **Nothing runs unchecked:** `setup.exe` only starts if its Microsoft signature is valid.
- **Your old Office stays** until the new files are complete and you have agreed to the removal.
- **Every stop has a reason:** the window shows what happened, what to do and an error ID. A log is written that you can share when you ask for help.

## Options

You don't need these for a normal installation.

| Option | What it does |
| --- | --- |
| `-CheckOnly` | Only checks the PC and writes a log. Nothing is downloaded, installed or removed. |
| `-DownloadOnly` | Only saves and checks the files, for example to install another PC from a USB drive. |
| `-Folder <path>` | Keeps the Office files in this folder. |

```powershell
powershell -ExecutionPolicy Bypass -File .\Install-OfficeHome2024.ps1 -CheckOnly
```

## If it stops

Do what the window says and run the script again. The log is in `C:\OfficeHome2024\Logs`. These are some of the error IDs:

| Error ID | Meaning |
| --- | --- |
| `NO-CONNECTION` | Microsoft's download server can't be reached. |
| `DISK-SPACE` | There isn't enough free space. The window says how much is needed. |
| `CLOCK-WRONG` | The date or time of the PC is wrong, so secure connections fail. |
| `OTHER-INSTALL` | Another installation is still running. |
| `SETUP-SIGNATURE` | The downloaded `setup.exe` isn't properly signed by Microsoft, so it wasn't started. |
| `REGION-BLOCKED` | Microsoft's installer refuses to work in the country it sees. The script explains this, but doesn't work around it. |

## How it was tested

- It installed Office on a new PC with Windows 11 Pro in December 2026.
- 270 automated tests passed with Windows PowerShell 5.1. They cover interrupted, stalled and damaged downloads, a full drive, a wrong clock, files that Microsoft didn't sign and installers that hang. They need a special test setup, so they aren't part of this repository.
- Not tested on a real PC yet: removing an older Office, a restart in the middle, and installing from a USB drive on a second PC.

## Good to know

This project isn't made or supported by Microsoft. It contains no Microsoft files: everything is downloaded from Microsoft's own servers when you run it. Microsoft, Office and Windows are trademarks of Microsoft.

Made by [mosesadera777-dev](https://github.com/mosesadera777-dev).
