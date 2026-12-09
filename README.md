## Project SearchPlugIns

The PlugIns are for the AdiFindInFiles-Project, see [here](https://github.com/lukas-adrian/AdiFindInFiles.git)

## Included PlugIns

| Project | Type | Files | Library | License |
|---|---|---|---|---|
| TextFilesKMP | search (default) | text files, every extension no other plugin handles | none | |
| SearchPdf | search | pdf | PdfPig | Apache 2.0 |
| SearchMSOffice | search | docx, xlsx, pptx and their macro/template variants | DocumentFormat.OpenXml | MIT |
| SearchLibreOffice | search | odt, ods, odp and their templates | none (zip and xml of .NET) | |
| PreviewText | preview | text files | AvalonEdit | MIT |
| PreviewPdf | preview | pdf | PdfiumViewer (see NuGet) | check on NuGet |
| PreviewLibreOffice | preview | odt, ods, odp and their templates | AvalonEdit | MIT |

Legacy binary formats like `.doc`, `.xls` and `.ppt` are not supported, they show up in the list of skipped files of the application.

## Create your own PlugIn

Use the project TextFilesKMP as an example.

Reference `PlugInBase` (not copied to the output, the application brings it), name the dll `*.fif.dll` (`<AssemblyName>MyPlugin.fif</AssemblyName>`) and set `<CopyLocalLockFileAssemblies>true</CopyLocalLockFileAssemblies>` so NuGet libraries land in the output folder. The plugin lives in its own folder below `PlugIns` of the application. Every plugin has its own `ID` (GUID) and lists its extensions. An extension may belong to only one plugin, a plugin can handle several extensions. Each project has a `copybuild.bat` that copies the build output into the PlugIns folder of the application.

### Search plugin

Inherit from `ISearchInFolderPlugIn`:

```csharp
public Task<List<FileSearchEventArgs>> SearchInFolder(
   List<String> lstAllFiles,
   String searchTerm,
   bool matchCase,
   bool wholeWord,
   IProgress<Int32> progress,
   CancellationToken cancellationToken);
```

* lstAllFiles, the files to search in (the application collects them and applies the size and date filter and the excluded folders)
* searchTerm, some search term
* matchCase, match case only
* wholeWord, search for the whole word only
* progress, is for the waiting bar
* cancellationToken, for cancelling

Raise the event `FileSearchCompleted` with the results:

* `ResultList`, the files with their hits (line, page, paragraph, sheet, column or row)
* `SkippedFiles` (optional), files that could not be searched with the reason. Catch exceptions per file, so one damaged file does not stop the whole search.

### Preview plugin

Inherit from `IPreviewPlugIn`. `GetPreviewControl` returns the control for a file, `GoTo` jumps to the hit with the values of `ParameterHelper` (`LineNumber`, `PageNumber`, `Cell`, `SearchText`).

### Compatibility

`PlugInBase` is shared by the application and all plugins. Changes there are only additive (new optional properties), so already built plugins keep working.

A plugin is executable code, so only use plugins from sources you trust.

## ToDo

* ~~PlugIns including PreviewWindow like TextFiles + TextPreViewWindow, PDF + PDF PreViewWindow~~
* ~~add optional page number and not only row number for PDFs~~
* ~~add more PlugIns like PDF, Office Documents, etc~~
* ~~LibreOffice plugins~~
* zip archives and e-mails (eml, msg) as plugins

## License

This project is licensed under the MIT License. See the [LICENSE](LICENSE.md) file for more details.
