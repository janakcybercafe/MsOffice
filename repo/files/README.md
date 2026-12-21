# `files/` Directory

This folder mirrors the structure of `installoffice/setup/files/` for your forked repository:

## Included Assets
- `configuration.xml` — Silent uninstall XML used by `office.ps1`.
- `images.png` — Window icon referenced by `office.ps1` and `download.ps1`.
- `install_office.png` — Screenshot displayed in `README.md`.

## Executables & Media (Add Before Pushing to GitHub)
For safety and repository size, third-party executables and large video/GIF files are not bundled in the web app workspace. Before running `office.ps1` or `download.ps1` against your GitHub repo, place these files inside `files/`:

1. **`setup.exe` (Recommended: Official Microsoft Copy)**
   - Download the latest Office Deployment Tool directly from Microsoft Download Center:
     `https://www.microsoft.com/en-us/download/details.aspx?id=49117`
   - Run `officedeploymenttool.exe /quiet /extract:.` and copy the verified `setup.exe` here.
   - Verify its Authenticode signer is **Microsoft Corporation** via:
     `Get-AuthenticodeSignature .\files\setup.exe`

2. **`setup16.exe` & `bin2013.exe` (Optional Legacy Click-to-Run)**
   - Only required if you intend to deploy legacy Office 2016/2013 selections from the upstream WPF menu.
   - Always verify digital signatures before hosting executables on your own GitHub repository.

3. **`office_install.gif` & `office-installation.mp4` (Optional Demo Media)**
   - Referenced in `README.md` if you want to display the animated preview screenshot.
