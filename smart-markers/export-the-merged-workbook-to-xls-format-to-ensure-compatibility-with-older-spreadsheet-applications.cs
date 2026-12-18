// Title: Merge multiple Excel workbooks and export to Excel 97‑2003 (.xls) using Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells merge two workbooks and save as XLS | how to copy worksheets from one workbook to another with Aspose.Cells | using XlsSaveOptions to preserve merged cells when exporting to XLS in .NET | convert several XLSX files into a single XLS file with Aspose.Cells | Aspose.Cells export merged workbook to Excel 97-2003 format C#
// Tags: merge multiple workbooks Aspose.Cells C# | copy worksheets between workbooks Aspose.Cells | save workbook as xls Aspose.Cells | XlsSaveOptions Excel 97-2003 compatibility | preserve merged cells when saving as xls Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace ExportMergedWorkbookToXls
{
    // The example creates sample XLSX files if they do not exist, loads two workbooks, copies all worksheets from the second workbook into the first, renames the sheets to avoid duplicates, configures XlsSaveOptions for Excel 97‑2003 compatibility (including merged cells handling), and saves the combined workbook as an XLS file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Define source workbook file names (can be any supported format)
                string sourceFile1 = "input1.xlsx";
                string sourceFile2 = "input2.xlsx";

                // Ensure source files exist; if not, create simple sample workbooks
                if (!File.Exists(sourceFile1))
                {
                    CreateSampleWorkbook(
                        sourceFile1,
                        "First",
                        new (string address, object value)[]
                        {
                            ("A1", "Item"),
                            ("B1", "Qty"),
                            ("A2", "Apple"),
                            ("B2", 10)
                        });
                    Console.WriteLine($"Created sample workbook: {sourceFile1}");
                }

                if (!File.Exists(sourceFile2))
                {
                    CreateSampleWorkbook(
                        sourceFile2,
                        "Second",
                        new (string address, object value)[]
                        {
                            ("A1", "Product"),
                            ("B1", "Price"),
                            ("A2", "Banana"),
                            ("B2", 0.5)
                        });
                    Console.WriteLine($"Created sample workbook: {sourceFile2}");
                }

                // Load the first workbook (this will become the merged workbook)
                Workbook mergedWorkbook = new Workbook(sourceFile1);
                Console.WriteLine($"Loaded workbook: {sourceFile1}");

                // Load the second workbook
                Workbook secondWorkbook = new Workbook(sourceFile2);
                Console.WriteLine($"Loaded workbook: {sourceFile2}");

                // Copy all worksheets from the second workbook into the merged workbook
                foreach (Worksheet sheet in secondWorkbook.Worksheets)
                {
                    // AddCopy expects the worksheet name, not the Worksheet object
                    int newIndex = mergedWorkbook.Worksheets.AddCopy(sheet.Name);
                    Console.WriteLine($"Copied worksheet '{sheet.Name}' to merged workbook as index {newIndex}");
                }

                // Optionally rename worksheets to avoid duplicate names
                for (int i = 0; i < mergedWorkbook.Worksheets.Count; i++)
                {
                    mergedWorkbook.Worksheets[i].Name = $"Sheet{i + 1}";
                }

                // Prepare XlsSaveOptions for Excel 97-2003 compatibility
                XlsSaveOptions saveOptions = new XlsSaveOptions
                {
                    MatchColor = true,      // Match the limited 56‑color palette
                    ClearData = false,      // Keep data after saving
                    MergeAreas = true,      // Handle merged cells correctly
                    SortNames = true,       // Deterministic output
                    RefreshChartCache = true
                };

                // Define output file name
                string outputFile = "merged_output.xls";

                // Save the merged workbook as XLS using the specified options
                mergedWorkbook.Save(outputFile, saveOptions);
                Console.WriteLine($"Merged workbook successfully saved as XLS: {outputFile}");
            }
            catch (Exception ex)
            {
                // Report any unexpected errors
                Console.Error.WriteLine($"Error: {ex.Message}");
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="filePath">Path where the workbook will be saved.</param>
        /// <param name="sheetName">Name of the worksheet.</param>
        /// <param name="cellData">Array of tuples where Item1 is cell address (e.g., "A1") and Item2 is the value.</param>
        private static void CreateSampleWorkbook(string filePath, string sheetName, (string address, object value)[] cellData)
        {
            try
            {
                Workbook wb = new Workbook();
                Worksheet ws = wb.Worksheets[0];
                ws.Name = sheetName;

                foreach (var (address, value) in cellData)
                {
                    ws.Cells[address].PutValue(value);
                }

                // Save as XLSX (modern format) – it will later be merged and saved as XLS
                wb.Save(filePath, SaveFormat.Xlsx);
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to create sample workbook '{filePath}': {ex.Message}");
            }
        }
    }
}
