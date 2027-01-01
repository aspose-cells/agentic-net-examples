// Title: Convert each worksheet of an Excel workbook to separate CSV files and generate a manifest.txt with file names and sizes using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells split workbook into individual CSV files per worksheet | How to generate a manifest file listing CSV part sizes with Aspose.Cells .NET | Export all sheets to CSV and record file sizes using Aspose.Cells in C# | Save each Excel sheet as a separate CSV and create a size report with Aspose.Cells | Aspose.Cells TxtSaveOptions CSV export per sheet with manifest generation
// Tags: Aspose.Cells per‑sheet CSV export | CSV manifest generation with file sizes | TxtSaveOptions comma delimiter Aspose.Cells | C# workbook to multiple CSV files | record CSV part sizes Aspose.Cells

using System;
using System.IO;
using System.Text;
using Aspose.Cells;

namespace AsposeCellsCsvSplit
{
    // The example loads an Excel workbook, creates the output folder, iterates through each worksheet, saves the active sheet as a CSV file using TxtSaveOptions (comma delimiter, UTF‑8), captures each file's size, builds a tab‑delimited manifest.txt listing file names and sizes plus a total size, and writes the manifest to the specified directory.
    class Program
    {
        static void Main(string[] args)
        {
            if (args.Length != 2)
            {
                Console.WriteLine("Usage: AsposeCellsCsvSplit <sourceWorkbookPath> <outputDirectory>");
                return;
            }

            string sourcePath = args[0];
            string outputDir = args[1];

            if (!File.Exists(sourcePath))
            {
                Console.WriteLine($"Error: Source workbook not found at '{sourcePath}'.");
                return;
            }

            try
            {
                // Ensure output directory exists
                Directory.CreateDirectory(outputDir);

                // Load the workbook (auto-detect format)
                Workbook workbook = new Workbook(sourcePath);
                int sheetCount = workbook.Worksheets.Count;

                if (sheetCount == 0)
                {
                    Console.WriteLine("The workbook contains no worksheets.");
                    return;
                }

                // Prepare manifest content
                StringBuilder manifestBuilder = new StringBuilder();
                manifestBuilder.AppendLine("Manifest of CSV parts generated from workbook:");
                manifestBuilder.AppendLine($"Source workbook: {Path.GetFileName(sourcePath)}");
                manifestBuilder.AppendLine($"Generated on: {DateTime.UtcNow:u}");
                manifestBuilder.AppendLine();
                manifestBuilder.AppendLine("FileName\tSize (bytes)");

                long totalSize = 0;

                // Options common to all CSV saves
                TxtSaveOptions saveOptions = new TxtSaveOptions
                {
                    Separator = ',',               // Use comma as delimiter
                    ExportAllSheets = false,       // Export only the active sheet
                    Encoding = Encoding.UTF8,
                    // Optional: keep the first row as header, trim blank rows, etc.
                };

                for (int i = 0; i < sheetCount; i++)
                {
                    // Activate the current worksheet
                    workbook.Worksheets.ActiveSheetIndex = i;
                    Worksheet sheet = workbook.Worksheets[i];

                    // Build CSV file name
                    string csvFileName = $"{Path.GetFileNameWithoutExtension(sourcePath)}_Sheet{i + 1}.csv";
                    string csvFullPath = Path.Combine(outputDir, csvFileName);

                    // Save only the active sheet as CSV
                    workbook.Save(csvFullPath, saveOptions);

                    // Get file size
                    FileInfo fi = new FileInfo(csvFullPath);
                    long size = fi.Length;
                    totalSize += size;

                    // Append entry to manifest
                    manifestBuilder.AppendLine($"{csvFileName}\t{size}");
                }

                // Append total size
                manifestBuilder.AppendLine();
                manifestBuilder.AppendLine($"Total size (bytes): {totalSize}");

                // Write manifest file
                string manifestPath = Path.Combine(outputDir, "manifest.txt");
                File.WriteAllText(manifestPath, manifestBuilder.ToString(), Encoding.UTF8);

                Console.WriteLine($"Successfully split workbook into {sheetCount} CSV file(s).");
                Console.WriteLine($"Manifest written to: {manifestPath}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during processing:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
