using System.Diagnostics;
using System.IO;
using System.IO.Compression;
using System.Text;
using System.Windows.Controls;
using System.Xml;
using ICSharpCode.AvalonEdit;
using PlugInBase;

namespace PreviewLibreOffice;

/// <summary>
/// Text preview for OpenDocument files, jumps to paragraph, slide or cell
/// </summary>
public class PreviewLibreOffice : IPreviewPlugIn
{
   private const string NsText = "urn:oasis:names:tc:opendocument:xmlns:text:1.0";
   private const string NsTable = "urn:oasis:names:tc:opendocument:xmlns:table:1.0";
   private const string NsDraw = "urn:oasis:names:tc:opendocument:xmlns:drawing:1.0";

   private TextEditor? _textEditor;

   // Slide number -> line of the slide header (odp)
   private readonly Dictionary<int, int> _pageLines = new();

   // "Sheet1!B7" -> line (ods)
   private readonly Dictionary<string, int> _cellLines = new();

   public string Name => "LibreOffice Preview";
   public String Description { get; } = "Text preview for OpenDocument files (odt, ods, odp)";
   public Guid ID { get; } = new Guid("c4e8b1d2-3a5f-4b7c-8d9e-1f2a3b4c5d6e");
   public List<string> Extensions { get; } = new() { ".odt", ".ods", ".odp", ".ott", ".ots", ".otp" };

   public Control GetPreviewControl(string filePath)
   {
      _pageLines.Clear();
      _cellLines.Clear();

      string sExt = Path.GetExtension(filePath).ToLowerInvariant();
      bool bText = sExt is ".odt" or ".ott";
      bool bSheet = sExt is ".ods" or ".ots";
      bool bSlides = sExt is ".odp" or ".otp";

      _textEditor = new TextEditor
      {
         FontFamily = new System.Windows.Media.FontFamily("Consolas"),
         FontSize = 12,
         IsReadOnly = true,
         WordWrap = true,
         // In text documents the line number is the paragraph number of the result list
         ShowLineNumbers = bText
      };

      try
      {
         _textEditor.Text = ExtractText(filePath, bSheet, bSlides);
      }
      catch (Exception ex)
      {
         _textEditor.Text = $"No preview available: {ex.Message}";
      }

      return _textEditor;
   }

   public void GoTo(ParameterHelper param)
   {
      if (_textEditor == null) return;

      int iLine;
      if (param.PageNumber.HasValue && _pageLines.TryGetValue(param.PageNumber.Value, out int iPageLine))
         iLine = iPageLine;
      else if (!string.IsNullOrEmpty(param.Cell) && _cellLines.TryGetValue(param.Cell, out int iCellLine))
         iLine = iCellLine;
      else if (param.LineNumber.HasValue)
         iLine = param.LineNumber.Value;
      else
         return;

      // Delay until the layout is done
      _textEditor.Dispatcher.BeginInvoke(new Action(() =>
      {
         try
         {
            if (iLine < 1 || iLine > _textEditor.Document.LineCount) return;

            _textEditor.ScrollToLine(iLine);
            var line = _textEditor.Document.GetLineByNumber(iLine);
            _textEditor.SelectionStart = line.Offset;
            _textEditor.SelectionLength = line.Length;
         }
         catch (Exception ex)
         {
            Debug.WriteLine($"Error in GoTo: {ex.Message}");
         }
      }), System.Windows.Threading.DispatcherPriority.Background);
   }

   private string ExtractText(string sFile, bool bSheet, bool bSlides)
   {
      using ZipArchive zip = ZipFile.OpenRead(sFile);
      ZipArchiveEntry? entry = zip.GetEntry("content.xml");
      if (entry == null)
         throw new InvalidDataException("content.xml not found, not an OpenDocument file");

      List<string> lines = new();
      List<(string Col, string Text)> rowCells = new();
      int iPage = 0;
      int iRow = 0, iRowCounter = 0, iCol = 0, iColCounter = 0;
      string sSheet = "";

      // Writes the collected cells of one spreadsheet row as one line
      void FlushRow()
      {
         if (rowCells.Count == 0) return;

         lines.Add($"{iRow}\t" + string.Join("\t", rowCells.Select(c => $"{c.Col}: {c.Text}")));
         foreach (var cell in rowCells)
            _cellLines[$"{sSheet}!{cell.Col}{iRow}"] = lines.Count;
         rowCells.Clear();
      }

      XmlReaderSettings settings = new() { DtdProcessing = DtdProcessing.Prohibit };
      using Stream stream = entry.Open();
      using XmlReader reader = XmlReader.Create(stream, settings);

      try
      {
         while (reader.Read())
         {
            if (reader.NodeType == XmlNodeType.EndElement)
            {
               if (bSheet && reader.NamespaceURI == NsTable && reader.LocalName == "table-row")
                  FlushRow();
               continue;
            }

            if (reader.NodeType != XmlNodeType.Element) continue;

            if (reader.NamespaceURI == NsTable)
            {
               switch (reader.LocalName)
               {
                  case "table":
                     sSheet = reader.GetAttribute("name", NsTable) ?? "";
                     iRowCounter = 0;
                     iColCounter = 0;
                     if (bSheet) lines.Add($"=== Sheet: {sSheet} ===");
                     break;
                  case "table-row":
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
               if (bSlides)
               {
                  lines.Add($"=== Slide {iPage} ===");
                  _pageLines[iPage] = lines.Count;
               }
            }
            else if (reader.NamespaceURI == NsText && (reader.LocalName == "p" || reader.LocalName == "h"))
            {
               string sText = ReadParagraphText(reader).Replace('\r', ' ').Replace('\n', ' ');

               if (bSheet)
               {
                  if (sText.Length > 0) rowCells.Add((ColumnName(iCol), sText));
               }
               else
                  lines.Add(sText);
            }
         }
      }
      catch (XmlException)
      {
         throw new InvalidDataException("content.xml is not readable, the file is damaged or password protected");
      }

      return string.Join("\n", lines);
   }

   private static string ReadParagraphText(XmlReader reader)
   {
      StringBuilder sb = new();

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
}