# WinMedia Builder

> Create FAT32-compatible Windows installation media with a simple graphical interface.

WinMedia Builder automatically splits large **install.wim** files, rebuilds a bootable Windows ISO, and can prepare a bootable USB drive with a FAT32 boot partition and optional NTFS partition for the remaining space.

No more DISM commands, DiskPart scripts, or manual ISO rebuilding.

![WinMedia Builder](WinMediaBuilder.png)

---

## Features

- ✅ Simple graphical interface with a dark Windows 11 look
- ✅ Drag and drop an ISO, WIM or ESD onto the window
- ✅ Supports Windows ISO, install.wim and install.esd, or **downloads Windows directly from Microsoft**
- ✅ Automatically splits `install.wim` into `.swm` files
- ✅ Rebuilds a bootable Windows ISO
- ✅ Source media is never modified
- ✅ Optional USB preparation
- ✅ Creates a FAT32 UEFI boot partition
- ✅ Optional NTFS partition for remaining storage
- ✅ Live progress and logging
- ✅ Background processing (responsive UI)
- ✅ Remembers previous settings
- ✅ Command-line mode for scripts and pipelines

### Customize Windows (optional)

- ✅ **Editions:** keep only the editions you need (smaller image, often no split needed)
- ✅ **Drivers:** add a folder of drivers, or download the driver pack for a Dell, HP or Lenovo model. Drivers go into Windows *and* the installer (boot.wim)
- ✅ **Windows updates:** the latest cumulative update from the Microsoft Update Catalog, plus Safe OS (WinRE) and Setup dynamic updates, or your own .msu/.cab files
- ✅ **Languages and features:** language packs and Features on Demand from the *Languages and Optional Features* ISO, a default language, and .NET Framework 3.5 from the Windows media
- ✅ **Windows Autopilot:** add an `AutopilotConfigurationFile.json` profile, and a hardware hash script (`Autopilot\Get-HardwareHash.cmd`) on the media

---

## Why?

UEFI systems require boot media formatted as **FAT32**.

Unfortunately, modern Windows installation images often contain an **install.wim** larger than the FAT32 4 GB file size limit.

WinMedia Builder solves this automatically by:

1. Extracting the Windows media
2. Locating the installation image
3. Splitting it into `.swm` parts
4. Rebuilding a bootable ISO
5. Optionally creating a correctly partitioned USB drive

---

## Workflow

```
Windows ISO
      │
      ▼
Extract media
      │
      ▼
Locate install.wim / install.esd
      │
      ▼
Split into .swm files
      │
      ▼
Rebuild bootable ISO
      │
      ▼
(Optional)
Prepare FAT32 + NTFS USB
```

---

## Download Windows from Microsoft

Click **Download** in step 1 to pick Windows 11 or Windows 10, the language, the architecture and *Business* (Enterprise, Pro, Education, volume license) or *Consumer* (Home, Pro, Education, retail). WinMedia Builder downloads the official ESD file from the Media Creation Tool catalog, checks it against Microsoft's SHA1, keeps it in the cache (`<work folder>\Cache`), and turns it into normal installation media.

---

## Command line

Everything in the window also works without it:

```powershell
# Split and rebuild an ISO
.\WinMediaBuilder.ps1 -Cli -SourcePath D:\ISO\Win11.iso

# Download Windows 11 Business in Danish, keep Enterprise, add HP drivers, the latest updates,
# .NET 3.5, an Autopilot profile and the hash script, then write USB disk 2
.\WinMediaBuilder.ps1 -Cli -Download -Language da-dk -Editions Enterprise `
    -DriverModel 'HP:EliteBook 840 14 inch G10' -Updates -DynamicUpdates -Feature NetFx3 `
    -AutopilotJson .\AutopilotConfigurationFile.json -AutopilotHashScript -UsbDisk 2

# Add Danish and make it the default (needs the Languages and Optional Features ISO)
.\WinMediaBuilder.ps1 -Cli -SourcePath D:\ISO\Win11.iso -LanguageSource D:\ISO\LOF.iso -AddLanguage da-DK -DefaultLanguage da-DK

# Look things up
.\WinMediaBuilder.ps1 -Cli -ListDownloads -Language da-dk
.\WinMediaBuilder.ps1 -Cli -ListEditions -SourcePath D:\ISO\Win11.iso
.\WinMediaBuilder.ps1 -Cli -FindDriver 'Latitude 7440'
.\WinMediaBuilder.ps1 -Cli -ListUsb
```

`Get-Help .\WinMediaBuilder.ps1 -Detailed` lists every option. Exit code 0 = success, 1 = failed, 2 = invalid arguments.

---

## Requirements

- Windows 10 or later
- Windows PowerShell 5.1 or PowerShell 7+
- Administrator privileges
- Windows ADK Deployment Tools (`oscdimg.exe`), needed for ISO sources and downloads. Its newer DISM is also used to service images
- Internet access for downloading Windows, driver packs and updates

If the Deployment Tools are missing, WinMedia Builder offers to install them. It installs only that one feature, not the full ADK or the WinPE add-on: through winget when available, otherwise with Microsoft's `adksetup.exe` (signature checked) and these switches:

```
adksetup.exe /quiet /norestart /ceip off /features OptionId.DeploymentTools
```

---

## Supported Sources

- Windows ISO
- install.wim
- install.esd

---

## USB Preparation

When enabled, WinMedia Builder can automatically:

- Erase the selected USB drive
- Create a FAT32 boot partition
- Create an optional NTFS partition using the remaining space
- Copy all Windows installation files
- Produce UEFI-compatible installation media

> **Warning**
>
> Preparing a USB drive is destructive and permanently erases all existing data.

---

## Output

The tool creates:

- Bootable Windows ISO
- Split `.swm` files
- Log file
- Optional bootable USB drive

The original Windows ISO or WIM is **never modified**.

---

## Technologies

- PowerShell
- WPF
- DISM
- DiskPart
- Windows ADK
- Oscdimg

---

## Roadmap

- [x] Drag & Drop support
- [x] CLI Support
- [x] Driver injection (folders and Dell / HP / Lenovo driver packs)
- [x] Language pack integration
- [x] Offline Windows Updates
- [x] Edition selection
- [x] Download Windows from Microsoft
- [x] Windows Autopilot profile and hardware hash script
- [ ] Unattend.xml support
- [ ] Test the new media in a Hyper-V VM
- [ ] Saved profiles

---

## License

MIT License

---

## Author

**Simon Hartmann Eriksen**

Microsoft MVP • Endpoint Management • Windows • macOS • Intune

If this project is useful, consider giving it a ⭐ on GitHub.
