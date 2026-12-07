using PlugInBase;
using System.Collections.Concurrent;
using System.Diagnostics;

namespace SearchText
{
   /// <summary>
   /// Searching through text files like cs, xml, txt, log, etc. It,s also a default search
   /// </summary>
   public sealed class SearchText : ISearchInFolderPlugIn
   {
      public event EventHandler<FileSearchEventArgs> FileSearchCompleted;
      public event EventHandler<string> DebugOutput;
      
      public String Name { get; } = "SearchText";
      public String Description { get; } = "Searching through text files like cs, xml, txt, log, etc. It,s also a default search";
      public Guid ID { get; } = new Guid("483be2b8-31d4-48ba-aa45-9dac1d8abe29");
      public List<string> Extensions { get; } = new List<string>();

      /// <summary>
      /// 
      /// </summary>
      /// <param name="lstAllFiles"></param>
      /// <param name="searchTerm"></param>
      /// <param name="matchCase"></param>
      /// <param name="wholeWord"></param>
      /// <param name="progress"></param>
      /// <param name="cancellationToken"></param>
      /// <returns></returns>
      public async Task<List<FileSearchEventArgs>> SearchInFolder(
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
         ConcurrentDictionary<String, UInt64>? dicLineNumbers = new();

         try
         {

            int processedFiles = 0;

            Parallel.ForEach(lstAllFiles, file =>
            {
               FileInfo fileInfo = new(file);

               Interlocked.Increment(ref totalFilesAllOut);

               if (cancellationToken.IsCancellationRequested)
               {
                  return;
               }


               try
               {
                  if (IsBinaryFile(file))
                     skipped.Add(new SkippedFile { FilePath = file, Reason = "binary file" });
                  else             
                  {
                     SearchResultFile? foundInFile = FileContainsTermUsingKMP(file, searchTerm, matchCase, wholeWord, dicLineNumbers);
                     if (foundInFile != null)
                     {
                        foundInFile.FileSizeBytes = Convert.ToUInt64(fileInfo.Length);
                        foundInFile.FileSize = $"Size: {Convert.ToUInt64(fileInfo.Length / 1024.0)} (kB)";
                        foundResults.Add(foundInFile);
                     }
                  }
               }
               catch (Exception ex)
               {
                  // Unreadable file (locked, no access): skip it, the search goes on
                  skipped.Add(new SkippedFile { FilePath = file, Reason = ex.Message });
               }

               int processed = Interlocked.Increment(ref processedFiles);
               int percentage = (int)(processed / (float)lstAllFiles.Count * 100);
               progress?.Report(percentage);
            });

            OnFileSearchCompleted(new FileSearchEventArgs(
               FileSearchEventArgs.Status.Completed,
               resultList: foundResults.ToList(),
               dicLineNumbers: dicLineNumbers.ToDictionary(),
               totalFilesAllOut: totalFilesAllOut)
               {
                  SkippedFiles = skipped.ToList()
               }
            );

            return new List<FileSearchEventArgs>
            {
               new(
                  FileSearchEventArgs.Status.Completed,
                  resultList: foundResults.ToList(),
                  dicLineNumbers: dicLineNumbers.ToDictionary(),
                  totalFilesAllOut: totalFilesAllOut)};

         }
         catch (Exception ex)
         {
            OnFileSearchCompleted(new FileSearchEventArgs(
               FileSearchEventArgs.Status.Error,
               resultList: foundResults.ToList(),
               dicLineNumbers: dicLineNumbers.ToDictionary(),
               totalFilesAllOut: totalFilesAllOut,
               value: ex.Message)
            {
               SkippedFiles = skipped.ToList()
            });

            return new List<FileSearchEventArgs>
            {
               new FileSearchEventArgs(
                  FileSearchEventArgs.Status.Error,
                  resultList: foundResults.ToList(),
                  dicLineNumbers: dicLineNumbers.ToDictionary(),
                  totalFilesAllOut: totalFilesAllOut,
                  value: ex.Message)
               {
                  SkippedFiles = skipped.ToList()
               }
            };
         }
      }

      private bool IsBinaryFile(string sFilePath)
      {
         byte[] buffer = new byte[8192];
         int read;
      
         using (FileStream fs = new(sFilePath, FileMode.Open, FileAccess.Read, FileShare.ReadWrite))
            read = fs.Read(buffer, 0, buffer.Length);
      
         // UTF-16/32 text contains NUL bytes, the BOM tells it apart from binary data
         if (read >= 2 && buffer[0] == 0xFF && buffer[1] == 0xFE) return false;
         if (read >= 2 && buffer[0] == 0xFE && buffer[1] == 0xFF) return false;
      
         return Array.IndexOf(buffer, (byte)0, 0, read) >= 0;
      }

      /// <summary>
      /// 
      /// </summary>
      /// <param name="filePath"></param>
      /// <param name="searchTerm"></param>
      /// <param name="dicLineNumbers"></param>
      private SearchResultFile? FileContainsTermUsingKMP(string filePath, string searchTerm, bool bMatchCaseIn, bool bWholeWordIn,ConcurrentDictionary<String, UInt64>? dicLineNumbers = null)
      {
         SearchResultFile? foundResults = null;

         try
         {
            using (StreamReader reader = new StreamReader(filePath))
            {
               string line;
               int lineNumber = 0;
               while ((line = reader.ReadLine()) != null)
               {
                  lineNumber++;
                  string lineLower = line.ToLower();
                  string searchTermLower = searchTerm.ToLower();

                  int nFoundIndex = KMPAlgorithm(lineLower, searchTermLower, bMatchCaseIn, bWholeWordIn);
                  if (nFoundIndex >= 0)
                  {
                     if (foundResults == null)
                     {
                        foundResults = new SearchResultFile
                        {
                           FilePath = filePath,
                        };
                     }

                     FoundItem item = new FoundItem();
                     item.LineNumber = lineNumber;
                     item.Result = line.Trim();

                     foundResults.FoundItems.Add(item);
                  }

                  if (foundResults != null)
                     foundResults.Count = $"Count: {Convert.ToUInt32(foundResults.FoundItems.Count)}";
               }

               if (dicLineNumbers != null && !dicLineNumbers.ContainsKey(filePath))
                  dicLineNumbers.TryAdd(filePath, (UInt64)new FileInfo(filePath).Length);
            }
         }
         catch (Exception ex)
         {
            OnFileSearchCompleted(new FileSearchEventArgs(
               FileSearchEventArgs.Status.Error,
               resultList: null,
               dicLineNumbers: dicLineNumbers.ToDictionary(),
               totalFilesAllOut: null,
               value: $"Error reading file {filePath}: {ex.Message}"));
         }

         return foundResults;
      }

      private int KMPAlgorithm(string text, string pattern, bool bMatchCaseIn, bool bWholeWordIn)
      {
         if (!bMatchCaseIn)
         {
            text = text.ToLower();
            pattern = pattern.ToLower();
         }
         
         int[] lps = new int[pattern.Length];
         int j = 0;
         int i = 1;
         while (i < pattern.Length)
         {
            if (pattern[i] == pattern[j])
            {
               j++;
               lps[i] = j;
               i++;
            }
            else
            {
               if (j != 0)
                  j = lps[j - 1];
               else
                  lps[i] = 0;
               i++;
            }
         }

         i = 0;
         j = 0;
         while (i < text.Length)
         {
            if (pattern[j] == text[i])
            {
               i++;
               j++;
            }
            
            if (j == pattern.Length)
            {
               // Check for whole-word match
               if (bWholeWordIn)
               {
                  bool isStartBoundary = (i - j == 0 || !char.IsLetterOrDigit(text[i - j - 1]));
                  bool isEndBoundary = (i >= text.Length || !char.IsLetterOrDigit(text[i]));

                  if (isStartBoundary && isEndBoundary)
                  {
                     return i - j; // Return start index of the match
                  }
               }
               else
               {
                  return i - j; // Return start index of the match for substring search
               }

               // Reset j for next potential match
               j = lps[j - 1];
            }

            if (i < text.Length && pattern[j] != text[i])
            {
               if (j != 0)
                  j = lps[j - 1];
               else
                  i++;
            }
         }

         return -1;
      }

      // Method to raise the event
      public void OnFileSearchCompleted(FileSearchEventArgs e)
      {
         FileSearchCompleted?.Invoke(this, e);
      }
      
      public void OnDebugOutput(string e)
      {
         DebugOutput?.Invoke(this, e);
      }
   }
}
