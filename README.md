<p align="center">
  <img src="docs/officehide-icon.png" width="112" height="112" alt="OfficeHide icon">
</p>

<h1 align="center">OfficeHide</h1>

OfficeHide hides files inside Word (`.docx`), Excel (`.xlsx`), and PowerPoint (`.pptx`) documents. It recompresses the source without changing the contents of its ZIP entries, then uses the space saved to store hidden files in Custom XML. If the package fits, OfficeHide pads it to **exactly the original number of bytes**. Use OfficeHide to verify and recover the hidden files.

![Same-size export example. Blue represents the DOCX, green the net increase from hiding a file, and red the padding. The hidden file is 20,000 bytes before packaging. The optimized document is 72,000 bytes, packaging adds a net 16,500 bytes, and padding adds 11,500 bytes. The final export is 100,000 bytes, matching the source DOCX.](docs/docx-budget.png)

## Quick start

On Windows, install the **.NET Framework 4.8 Developer Pack** and Visual Studio 2022 Build Tools (MSBuild 17.14) with the **.NET desktop build tools** workload, or use a compatible newer version. Put the Windows build of `ect.exe` in the project's `Tools` directory. Run this command from the project root.

```powershell
pwsh -File .\build.ps1
```

If PowerShell's execution policy blocks the script, run MSBuild directly from Visual Studio Developer PowerShell.

```powershell
msbuild .\DocxAttachmentManager.csproj /t:Rebuild /p:Configuration=Release /p:Platform=AnyCPU /m /nologo
```

Open the resulting `bin\Release\OfficeHide.exe`. The app needs Windows and .NET Framework 4.8 and can run without Microsoft Office. The build embeds ECT in the executable. On first use, the app extracts ECT to a per-run temporary directory and attempts to clean it up on normal exit. When distributing the app, include the license files required by the ECT version you use and its dependencies. [ECT releases](https://github.com/fhanau/Efficient-Compression-Tool/releases) · [ECT source and license](https://github.com/fhanau/Efficient-Compression-Tool)

## Usage

1. On **Hide Files**, drop one `.docx`, `.xlsx`, or `.pptx` into **Source Office file**, or click the empty zone to browse. With just a source file selected, **Analyze** shows a conservative raw-byte budget (`≤`) for arbitrary contents across up to 1,000 files, plus a separate one-file budget. It measures the actual source's packaging overhead and budgets for Base64 and worst-case filename and record overhead with the payload stored without compression. If the budget is unavailable, **Merge** can still determine whether a specific selection fits.
2. Drop one or more files into **Hidden Files**, or click the empty zone to browse. The zone lists the selected files and still accepts drops. Select **×** next to a file to remove it from the selection. With only hidden files selected, **Analyze** measures the net packaging cost and estimates the minimum DOCX size from the random alphanumeric Word benchmark. It interpolates between observed samples and labels extrapolation beyond the largest sample (272,409 B saved as DOCX, 6,629 B reclaimed by ECT). Use **Merge** on your actual source to check whether it fits.
3. Select **Merge** to prepare the package and calculate its padding. If you've already analyzed the source and changed the hidden files, **Preview Size** also recalculates the package. **Export Same-Size File** is available when the package fits. The right panel displays the source size, hidden files' size, space saved by recompression, and final size. Values of at least 1 KiB also display a readable conversion.
4. On **Recover Files**, drop the Office file into the box or click the empty zone to browse, then select **Recover Files**. The app writes the files to a new `Extracted-xxxxxxxx` subfolder, prefixes names with numbers such as `0001-`, and shows the recovered names and sizes in a results window.
5. Open **Run Log** to see packaging details and errors. The log and its **Clear log** button remain available while an operation is running. Errors also appear in a dismissible banner at the top of the window.

## Examples

Each [example folder](examples/) contains a source document, its same-size export, and the two files used as payloads. The demo sources have extra compressible space so the examples can be reproduced with the included ECT. To recreate an example, select its source and both files from its `hidden` folder, then select **Merge** and **Export Same-Size File**. You can also select the included same-size file directly on **Recover Files** and compare the recovered payloads with the originals.

| Format | Source file | Same-size export | Hidden files | Size of each Office file |
| --- | --- | --- | --- | ---: |
| Word | [source.docx](examples/docx/source.docx) | [same-size.docx](examples/docx/same-size.docx) | [Payloads](examples/docx/hidden/) | 28,989 B |
| Excel | [source.xlsx](examples/xlsx/source.xlsx) | [same-size.xlsx](examples/xlsx/same-size.xlsx) | [Payloads](examples/xlsx/hidden/) | 17,620 B |
| PowerPoint | [source.pptx](examples/pptx/source.pptx) | [same-size.pptx](examples/pptx/same-size.pptx) | [Payloads](examples/pptx/hidden/) | 48,496 B |

The Windows Properties screenshots show the source on the left and the same-size export on the right. Windows may update the last-access time when a file is read during recovery or verification.

### Word

![Windows Properties for source.docx and same-size.docx, both 28,989 bytes](examples/docx/properties.png)

![OfficeHide lists the two files recovered from the Word example](examples/docx/recovered.png)

### Excel

![Windows Properties for source.xlsx and same-size.xlsx, both 17,620 bytes](examples/xlsx/properties.png)

![OfficeHide lists the two files recovered from the Excel example](examples/xlsx/recovered.png)

### PowerPoint

![Windows Properties for source.pptx and same-size.pptx, both 48,496 bytes](examples/pptx/properties.png)

![OfficeHide lists the two files recovered from the PowerPoint example](examples/pptx/recovered.png)

## How it works

The supported Office Open XML files are ZIP packages that follow the Open Packaging Conventions (OPC). OfficeHide follows the package's Office document relationship to the main part and uses that part's content type to identify a Word document, Excel workbook, or PowerPoint presentation. [Microsoft Learn on the Open XML SDK](https://learn.microsoft.com/en-us/office/open-xml/about-the-open-xml-sdk)

1. **Recompress the archive.** ECT recompresses a copy of the ZIP with individual PNG and JPEG optimization disabled. OfficeHide compares the name, uncompressed size, and SHA-256 hash of every non-directory entry before and after. It rejects any mismatch and uses the original copy if recompression makes the file larger.
2. **Hide the files and measure again.** OfficeHide encodes each file as Base64 and records its name, byte count, and SHA-256 hash in `customXml/attachments-*.xml`. It adds package relationships for the data and its properties, then runs ECT again. If that result exceeds the source size, OfficeHide also tries a package with the payload stored without compression. The preview measures the entire candidate package.
3. **Pad to the original size.** If the package exceeds the source document's size, OfficeHide blocks same-size export. If it falls short, the app first tries to extend the ZIP comment, whose total size can be up to 65,535 bytes. If the comment has too little room, the app writes a marked, uncompressed OPC padding part and uses the comment to make up the remaining bytes.
4. **Verify and recover the files.** OfficeHide follows the main document's Custom XML relationships, decodes each hidden file, and checks its byte count and SHA-256 hash. If verification fails, it removes the recovery directory created for that operation.

## Properties preserved on export

- OfficeHide checks that the Office core, extended, and custom document property parts are byte-for-byte unchanged. These parts hold properties such as author, title, and custom fields when the source contains them.
- After saving the file at its final path, OfficeHide reapplies the source's creation, modification, and last-access timestamps and its Windows archive, hidden, read-only, system, and not-content-indexed flags. If the destination cannot retain a value, the exported file remains available and the **Run Log** records a warning. Windows or another application can update the values later. [Windows file timestamps](https://learn.microsoft.com/en-us/windows/win32/fileio/setting-and-getting-the-timestamp-of-a-file)
- The output is a separate file with its own path, filesystem identity, and storage allocation. Same-size export keeps the original byte count. Permissions, ownership, and filesystem-specific metadata are outside the preservation scope.

## Formats and limits

- Supported inputs and outputs are unencrypted Transitional Office Open XML files with the `.docx`, `.xlsx`, or `.pptx` extension. Each operation can hide or recover up to **1,000 files and 64 MiB before encoding**. Usable capacity depends on the source document and the files being hidden.
- Hidden files live in the package's Custom XML. Anyone who can read the Office package can access the Base64 data. SHA-256 verifies that each recovered file matches the stored record.
- Resaving in an Office app or repackaging with another tool can remove the padding or change the Custom XML. Recheck the file size and try recovery after saving if those properties matter. Adding parts or relationships can also affect an existing package signature.

## Source files

| File | Responsibility |
| --- | --- |
| [MainWindow.xaml.cs](MainWindow.xaml.cs) | File selection, drag and drop, previews, and export |
| [ArchiveEngine.cs](ArchiveEngine.cs) | ECT integration and verification of ZIP entries and Office properties |
| [OfficePackageFormat.cs](OfficePackageFormat.cs) | Identifying Word, Excel, and PowerPoint packages |
| [CustomXmlEngine.cs](CustomXmlEngine.cs) | Hiding, verifying, and recovering files through Custom XML |
| [FileMetadata.cs](FileMetadata.cs) | Preserving Windows file dates and basic attributes on export |
| [PaddingEngine.cs](PaddingEngine.cs) | ZIP comment and OPC part padding |
