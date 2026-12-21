// Title: C# batch processing of up to 100 Excel workbooks with Aspose.Cells – add author/title metadata, custom ProcessedDate property, and remove unused styles
// Common Searches: How can I add Author and Title built‑in properties to many Excel files using Aspose.Cells in a C# console app? | Aspose.Cells C# remove unused styles from a collection of workbooks in a batch job | Set a custom document property such as ProcessedDate while looping through Excel files with Aspose.Cells | Limit processing to the first 100 Excel workbooks in a folder using Aspose.Cells and C# | Save processed workbooks as .xlsx while preserving original filenames with Aspose.Cells
// Tags: batch workbook processing Aspose.Cells C# | add built‑in document properties Author Title Aspose.Cells | remove unused cell styles Aspose.Cells | add custom ProcessedDate property Aspose.Cells | process up to 100 Excel files C#

using System;
using System.IO;
using Aspose.Cells;

namespace BatchWorkbookProcessor
{
    // The C# console program scans an input folder, loads up to 100 Excel workbooks (XLSX, XLS, XLSM, XLSB, ODS) with Aspose.Cells, optionally sets the Author and Title built‑in properties, adds or updates a custom "ProcessedDate" property, removes any styles that are not referenced by cells, and saves each workbook as an .xlsx file to the output folder while keeping the original file name.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: BatchWorkbookProcessor <inputFolder> <outputFolder> [author] [title]");
                return;
            }

            string inputFolder = args[0];
            string outputFolder = args[1];
            string author = args.Length > 2 ? args[2] : null;
            string title = args.Length > 3 ? args[3] : null;

            if (!Directory.Exists(inputFolder))
            {
                Console.WriteLine($"Error: Input folder \"{inputFolder}\" does not exist.");
                return;
            }

            if (!Directory.Exists(outputFolder))
            {
                try
                {
                    Directory.CreateDirectory(outputFolder);
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error: Could not create output folder \"{outputFolder}\". {ex.Message}");
                    return;
                }
            }

            // Get up to 100 workbook files (any Excel format supported by Aspose.Cells)
            string[] workbookFiles = Directory.GetFiles(inputFolder, "*.*", SearchOption.TopDirectoryOnly);
            int processedCount = 0;

            foreach (string filePath in workbookFiles)
            {
                if (processedCount >= 100)
                    break;

                // Filter by typical Excel extensions
                string ext = Path.GetExtension(filePath).ToLowerInvariant();
                if (ext != ".xlsx" && ext != ".xls" && ext != ".xlsm" && ext != ".xlsb" && ext != ".ods")
                    continue;

                string fileName = Path.GetFileName(filePath);
                Console.WriteLine($"Processing [{processedCount + 1}/100]: {fileName}");

                try
                {
                    // Load the workbook
                    Workbook workbook = new Workbook(filePath);

                    // Add optional built‑in metadata
                    if (!string.IsNullOrEmpty(author))
                    {
                        workbook.BuiltInDocumentProperties["Author"].Value = author;
                    }

                    if (!string.IsNullOrEmpty(title))
                    {
                        workbook.BuiltInDocumentProperties["Title"].Value = title;
                    }

                    // Add a custom property indicating processing timestamp
                    string customPropName = "ProcessedDate";
                    string processedDate = DateTime.UtcNow.ToString("o"); // ISO 8601 format
                    if (workbook.CustomDocumentProperties[customPropName] != null)
                    {
                        workbook.CustomDocumentProperties[customPropName].Value = processedDate;
                    }
                    else
                    {
                        workbook.CustomDocumentProperties.Add(customPropName, processedDate);
                    }

                    // Remove any styles that are not used by any cell
                    workbook.RemoveUnusedStyles();

                    // Save to output folder preserving original file name
                    string outputPath = Path.Combine(outputFolder, fileName);
                    workbook.Save(outputPath, SaveFormat.Xlsx);

                    Console.WriteLine($"Successfully saved to \"{outputPath}\"");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to process \"{fileName}\": {ex.Message}");
                }

                processedCount++;
            }

            Console.WriteLine($"Batch processing completed. Total workbooks processed: {processedCount}");
        }
    }
}
