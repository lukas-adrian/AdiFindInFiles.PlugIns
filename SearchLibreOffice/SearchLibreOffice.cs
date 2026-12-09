using System.Collections.Concurrent;
using System.IO.Compression;
using System.Text;
using System.Xml;
using PlugInBase;

namespace SearchLibreOffice;

public class SearchLibreOffice : ISearchInFolderPlugIn
{
   public event EventHandler<FileSearchEventArgs> FileSearchCompleted;
   public event EventHandler<string> DebugOutput;

   public String Name { get; } = "SearchLibreOffice";
   public String Description { get; } = "Searching through LibreOffice / OpenDocument files (odt, ods, odp)";
   public Guid ID { get; } = new Guid("7d3c2a9e-5b4f-4e1a-9c61-2f8a0b6d4e35");
   public List<string> Extensions { get; } = new List<String> { ".odt", ".ods", ".odp", ".ott", ".ots", ".otp" };

   private const string NsText = "urn:oasis:names:tc:opendocument:xmlns:text:1.0";
   private const string NsTable = "urn:oasis:names:tc:opendocument:xmlns:table:1.0";
   private const string NsDraw = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";

   public void OnFileSearchCompleted(FileSearchEventArgs e)
   {
      FileSearchCompleted?.Invoke(this, e);
   }

   public void OnDebugOutput(string e)
   {
      DebugOutput?.Invoke(this, e);
   }

   public Task<List<FileSearchEventArgs>> SearchInFolder(
      List<String> lstAllFiles,
      String searchTerm,
      bool matchCase,
      bool wholeWord,
      IProgress<Int32> progress,
      CancellationToken cancellationToken)
   {
      ConcurrentBag<SearchResultFile> foundResults = new();
      ConcurrentBag<SkippedFile> skipped = new();
      int totalFilesAllOut = 0;
      int processedFiles = 0;

      try
      {
         Parallel.ForEach(lstAllFiles, file =>
         {
            Interlocked.Increment(ref totalFilesAllOut);

            if (cancellationToken.IsCancellationRequested)
               return;

            try
            {
               List<FoundItem> lstItems = SearchInOdfFile(file, searchTerm, matchCase, wholeWord, cancellationToken);
               if (lstItems.Count > 0)
               {
                  FileInfo fileInfo = new(file);
                  SearchResultFile resultFile = new()
                  {
                     FilePath = file,
                     FileSizeBytes = Convert.ToUInt64(fileInfo.Length),
                     FileSize = $"Size: {Convert.ToUInt64(fileInfo.Length / 1024.0)} (kB)"
                  };

                  foreach (FoundItem item in lstItems)
                     resultFile.FoundItems.Add(item);

                  foundResults.Add(resultFile);
               }
            }
            catch (Exception ex)
            {
               // Damaged or password protected file: skip it, the search goes on
               skipped.Add(new SkippedFile { FilePath = file, Reason = ex.Message });
            }

            int processed = Interlocked.Increment(ref processedFiles);
            progress?.Report((int)(processed / (float)lstAllFiles.Count * 100));
         });

         FileSearchEventArgs args = new(
            FileSearchEventArgs.Status.Completed,
            resultList: foundResults.ToList(),
            dicLineNumbers: new Dictionary<String, UInt64>(),
            totalFilesAllOut: totalFilesAllOut)
         {
            SkippedFiles = skipped.ToList()
         };

         OnFileSearchCompleted(args);
         return Task.FromResult(new List<FileSearchEventArgs> { args });
      }
      catch (Exception ex)
      {
         FileSearchEventArgs args = new(
            FileSearchEventArgs.Status.Error,
            resultList: foundResults.ToList(),
            dicLineNumbers: new Dictionary<String, UInt64>(),
            totalFilesAllOut: totalFilesAllOut,
            value: ex.Message);

         OnFileSearchCompleted(args);
         return Task.FromResult(new List<FileSearchEventArgs> { args });
      }
   }

   private List<FoundItem> SearchInOdfFile(string sFile, string sTerm, bool bMatchCase, bool bWholeWord, CancellationToken token)
   {
      List<FoundItem> lstResult = new();

      string sExt = Path.GetExtension(sFile).ToLowerInvariant();
      bool bSheet = sExt is ".ods" or ".ots";
      bool bSlides = sExt is ".odp" or ".otp";

      using ZipArchive zip = ZipFile.OpenRead(sFile);
      ZipArchiveEntry? entry = zip.GetEntry("content.xml");
      if (entry == null)
         throw new InvalidDataException("content.xml not found, not an OpenDocument file");

      XmlReaderSettings settings = new() { DtdProcessing = DtdProcessing.Prohibit, IgnoreWhitespace = false };

      int iParagraph = 0, iPage = 0;
      int iRow = 0, iRowCounter = 0, iCol = 0, iColCounter = 0;
      string sSheet = "";

      try
      {
         using Stream stream = entry.Open();
         using XmlReader reader = XmlReader.Create(stream, settings);

         while (reader.Read())
         {
            if (token.IsCancellationRequested) break;
            if (reader.NodeType != XmlNodeType.Element) continue;

            if (reader.NamespaceURI == NsTable)
            {
               switch (reader.LocalName)
               {
                  case "table":
                     sSheet = reader.GetAttribute("name", NsTable) ?? "";
                     iRowCounter = 0;
                     iColCounter = 0;
                     break;
                  case "table-row":
                     // Repeated rows count for the numbering, a hit is reported for the first one
                     iRow = iRowCounter + 1;
                     iRowCounter += RepeatCount(reader, "number-rows-repeated");
                     iColCounter = 0;
                     break;
                  case "table-cell":
                  case "covered-table-cell":
                     iCol = iColCounter + 1;
                     iColCounter += RepeatCount(reader, "number-columns-repeated");
                     break;
               }
            }
            else if (reader.NamespaceURI == NsDraw && reader.LocalName == "page")
            {
               iPage++;
            }
            else if (reader.NamespaceURI == NsText && (reader.LocalName == "p" || reader.LocalName == "h"))
            {
               iParagraph++;
               string sText = ReadParagraphText(reader);

               if (sText.Length > 0 && IsMatch(sText, sTerm, bMatchCase, bWholeWord))
               {
                  FoundItem item = new() { Result = sText.Trim() };

                  if (bSheet)
                  {
                     item.Sheet = sSheet;
                     item.Row = iRow;
                     item.Column = ColumnName(iCol);
                  }
                  else if (bSlides)
                     item.Page = iPage;
                  else
                     item.ParagraphNumber = iParagraph;

                  lstResult.Add(item);
               }
            }
         }
      }
      catch (XmlException)
      {
         throw new InvalidDataException("content.xml is not readable, the file is damaged or password protected");
      }

      return lstResult;
   }

   private static string ReadParagraphText(XmlReader reader)
   {
      StringBuilder sb = new();

      // The subtree reader leaves the main reader on the end of the paragraph
      using XmlReader sub = reader.ReadSubtree();
      while (sub.Read())
      {
         switch (sub.NodeType)
         {
            case XmlNodeType.Text:
            case XmlNodeType.CDATA:
            case XmlNodeType.Whitespace:
            case XmlNodeType.SignificantWhitespace:
               sb.Append(sub.Value);
               break;
            case XmlNodeType.Element when sub.NamespaceURI == NsText:
               if (sub.LocalName == "s")
               {
                  int.TryParse(sub.GetAttribute("c", NsText), out int iCount);
                  sb.Append(' ', Math.Clamp(iCount, 1, 1000));
               }
               else if (sub.LocalName == "tab")
                  sb.Append('\t');
               else if (sub.LocalName == "line-break")
                  sb.Append(' ');
               break;
         }
      }

      return sb.ToString();
   }

   private static int RepeatCount(XmlReader reader, string sAttribute)
   {
      return int.TryParse(reader.GetAttribute(sAttribute, NsTable), out int iCount) && iCount > 0 ? iCount : 1;
   }

   private static string ColumnName(int iColumn)
   {
      StringBuilder sb = new();
      for (int n = iColumn; n > 0; n = (n - 1) / 26)
         sb.Insert(0, (char)('A' + (n - 1) % 26));
      return sb.ToString();
   }

   private static bool IsMatch(string sText, string sTerm, bool bMatchCase, bool bWholeWord)
   {
      if (string.IsNullOrEmpty(sTerm)) return false;

      StringComparison comparison = bMatchCase ? StringComparison.Ordinal : StringComparison.OrdinalIgnoreCase;
      int iIndex = 0;

      while ((iIndex = sText.IndexOf(sTerm, iIndex, comparison)) >= 0)
      {
         if (!bWholeWord) return true;

         // Whole word: the characters around the hit must not be letters or digits
         bool bStartOk = iIndex == 0 || !char.IsLetterOrDigit(sText[iIndex - 1]);
         int iEnd = iIndex + sTerm.Length;
         bool bEndOk = iEnd >= sText.Length || !char.IsLetterOrDigit(sText[iEnd]);
         if (bStartOk && bEndOk) return true;

         iIndex++;
      }

      return false;
   }
}