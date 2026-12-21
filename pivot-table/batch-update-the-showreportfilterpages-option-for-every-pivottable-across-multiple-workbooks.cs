// Title: Batch enable ShowReportFilterPage for every PivotTable across multiple Excel workbooks with Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells iterate all workbooks in a folder and call ShowReportFilterPage on each PivotTable | How to set ShowReportFilterPage for every page field in PivotTables across many Excel files using Aspose.Cells | Batch processing Excel files to display pivot table report filter pages with Aspose.Cells .NET | Update PivotTable report filter pages in bulk for .xlsx, .xlsm, .xlsb files using Aspose.Cells | Save modified workbooks preserving original format after changing PivotTable ShowReportFilterPage in C#
// Tags: Aspose.Cells batch update pivot table ShowReportFilterPage | C# iterate worksheets pivot tables Aspose.Cells | preserve original Excel format Aspose.Cells save | process multiple Excel workbooks Aspose.Cells | enable report filter page for pivot fields Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace BatchPivotReportFilterUpdater
{
    // The C# console app accepts input and output folder paths, loads each Excel workbook (*.xlsx, *.xls, *.xlsm, *.xlsb) from the input folder, iterates through all worksheets and their PivotTables, and calls ShowReportFilterPage for every page field. After updating, it saves each workbook to the output folder while preserving the original file format.
    class Program
    {
        static void Main(string[] args)
        {
            string inputFolder;
            string outputFolder;

            // Resolve arguments
            if (args.Length >= 2)
            {
                inputFolder = args[0];
                outputFolder = args[1];
            }
            else
            {
                Console.WriteLine("Please provide the input and output folder paths.");
                Console.Write("Input folder: ");
                inputFolder = Console.ReadLine()?.Trim('"') ?? string.Empty;
                Console.Write("Output folder: ");
                outputFolder = Console.ReadLine()?.Trim('"') ?? string.Empty;
            }

            // Validate folders
            if (!Directory.Exists(inputFolder))
            {
                Console.Error.WriteLine($"Error: Input folder does not exist: {inputFolder}");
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
                    Console.Error.WriteLine($"Error: Could not create output folder '{outputFolder}'. {ex.Message}");
                    return;
                }
            }

            // Supported Excel extensions
            string[] extensions = new[] { "*.xlsx", "*.xls", "*.xlsm", "*.xlsb" };
            var files = new System.Collections.Generic.List<string>();
            foreach (var ext in extensions)
            {
                files.AddRange(Directory.GetFiles(inputFolder, ext, SearchOption.TopDirectoryOnly));
            }

            if (files.Count == 0)
            {
                Console.WriteLine("No Excel files found in the input folder.");
                return;
            }

            Console.WriteLine($"Found {files.Count} workbook(s). Processing...");

            foreach (var filePath in files)
            {
                try
                {
                    Console.WriteLine($"Processing: {Path.GetFileName(filePath)}");
                    // Load workbook
                    Workbook workbook = new Workbook(filePath);

                    // Iterate through all worksheets
                    foreach (Worksheet sheet in workbook.Worksheets)
                    {
                        // Iterate through all pivot tables in the worksheet
                        foreach (PivotTable pivot in sheet.PivotTables)
                        {
                            // Ensure there are page fields before calling ShowReportFilterPage
                            if (pivot.PageFields != null && pivot.PageFields.Count > 0)
                            {
                                foreach (PivotField pageField in pivot.PageFields)
                                {
                                    // Show report filter page for each page field
                                    pivot.ShowReportFilterPage(pageField);
                                }
                            }
                        }
                    }

                    // Determine output file path (preserve original name)
                    string outputPath = Path.Combine(outputFolder, Path.GetFileName(filePath));

                    // Save the modified workbook (preserve original format)
                    SaveFormat format = GetSaveFormatFromExtension(Path.GetExtension(filePath));
                    workbook.Save(outputPath, format);

                    Console.WriteLine($"Saved updated workbook to: {outputPath}");
                }
                catch (Exception ex)
                {
                    // Do not hide failures – report them clearly
                    Console.Error.WriteLine($"Failed to process '{filePath}'. Exception: {ex.Message}");
                }
            }

            Console.WriteLine("Batch processing completed.");
        }

        /// <summary>
        /// Maps a file extension to the corresponding Aspose.Cells SaveFormat.
        /// </summary>
        private static SaveFormat GetSaveFormatFromExtension(string extension)
        {
            switch (extension?.ToLowerInvariant())
            {
                case ".xlsx":
                    return SaveFormat.Xlsx;
                case ".xls":
                    return SaveFormat.Excel97To2003;
                case ".xlsm":
                    return SaveFormat.Xlsm;
                case ".xlsb":
                    return SaveFormat.Xlsb;
                default:
                    // Default to Xlsx if unknown
                    return SaveFormat.Xlsx;
            }
        }
    }
}
