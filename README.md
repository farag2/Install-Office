## Download Microsoft 365 (formely Office 365) & Microsoft Office 2024 LTSC with PowerShell

## How-to

[How-to](https://github.com/user-attachments/assets/a817fa3b-d41f-46af-9386-cae939628cdb)

* Download [latest](https://github.com/farag2/Install-Office/releases/latest) archive and expand it
* Open PowerShell console as admin and change execution policy

  ```powershell
  Set-ExecutionPolicy -ExecutionPolicy Bypass -Force
  ```

* Open expanded `Office` folder in PowerShell console and choose which Office to download

* Configure which components to download
  * Branch:
    * ProPlus2024Volume
    * O365ProPlusRetail
  * Channel
    * Current
    * PerpetualVL2024
    * SemiAnnual
  * Components
    * Access
    * OneDrive
    * Outlook
    * Word
    * Excel
    * OneNote
    * Publisher
    * PowerPoint
    * Teams
    * Project Pro 2024
    * Visio Pro 2024
  * Language
    * Office interface languages: `en-us`, `ru-ru`, `de-de`, etc. The first one is the primary language. Press <kbd>Tab</kbd> to list all supported languages
    * `en-gb`, `fr-ca`, `es-mx` are not available for Project and Visio
  * ProofingTools (optional)
    * Spell checking for languages you don't need as interface languages: `uk-ua`, `kk-kz`, etc. Languages from `-Language` already include it
  * See [supported languages](https://learn.microsoft.com/en-us/microsoft-365-apps/deploy/overview-deploying-languages-microsoft-365-apps#languages-culture-codes-and-companion-proofing-languages)

  ```powershell
  .\Download.ps1 -Branch ProPlus2024Volume -Channel PerpetualVL2024 -Components Excel, OneDrive, PowerPoint, Word -Language en-us
  .\Download.ps1 -Branch O365ProPlusRetail -Channel Current -Components Excel, OneDrive, Outlook, PowerPoint, Teams, Word -Language ru-ru, en-us -ProofingTools uk-ua
  ```

  * There won't be any messages in console while Office is being downloaded
  * When Office is downloaded you can find a new `Office` folder in script folder.
* Do not move downloaded `Office` folder to another location as `Install.ps1` script has a link to `setup.exe`
* Run `.\Install.ps1` as admin to install Office you downloaded

## Addendum

`Microsoft Office 2024 & Microsoft 365` support `Windows 10` & `Windows 11` only

## `Configure_Office.ps1` provides the following features

<details>
  <summary>List</summary>

* General
* Remove diagnostics tracking scheduled tasks
* Do not send additional diagnostic and usage data to Microsoft
* Disable LinkedIn features in Office applications
* Turn off the cloud features
* Turn on Touch/Mouse Mode

* Word
  * Do not show the Start screen when application starts
  * Do not open e-mail attachments and other uneditable files in reading view
  * Disable Protected View for files originating from the Internet
  * Disable Protected View for files located in potentially unsafe locations
  * Disable Protected View for Outlook attachments
  * Show the ruler
  * Save AutoRecover information every 3 minutes
  * Enable the "Draw" tab
  * Enable the "Developer" tab
  * Remove Adobe Acrobat Pro DC COM Add-ins

* Excel
  * Do not show the Start screen when application starts
  * Disable Protected View for files originating from the Internet
  * Disable Protected View for files located in potentially unsafe locations
  * Disable Protected View for Outlook attachments
  * Save AutoRecover information every 3 minutes
  * Enable the "Draw" tab
  * Enable the "Developer" tab

</details>

## Links

* [Configure Office](https://config.office.com/deploymentsettings)
* Overview of update channels
  * <https://learn.microsoft.com/en-us/deployoffice/overview-update-channels>
  * <https://learn.microsoft.com/en-us/microsoft-365/troubleshoot/installation/product-ids-supported-office-deployment-click-to-run>
* [Office Deployment Tool](https://www.microsoft.com/en-us/download/details.aspx?id=49117)
* [Deploy Office](https://learn.microsoft.com/en-us/deployoffice/deployment-guide-microsoft-365-apps)
* [GetHelpCmd (ex-SaRA)](https://learn.microsoft.com/en-us/troubleshoot/microsoft-365/admin/miscellaneous/get-help-command-line-overview)
* [OffScrubC2R.vbs 2.19](https://github.com/farag2/Office/tree/master/Office_Uninstall)
