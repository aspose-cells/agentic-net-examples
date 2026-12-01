// Title: How to capture and log workbook load warnings for filtered Excel files using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# retrieve warning messages when opening a workbook with AutoFilter | C# warning callback to collect load warnings from Excel files using Aspose.Cells | Diagnosing data loss in Aspose.Cells by logging workbook load warnings | How to use IWarningCallback to capture warnings after loading an Excel workbook in .NET | Sample code for collecting warning info from a filtered workbook with Aspose.Cells
// Tags: Aspose.Cells IWarningCallback implementation | capture workbook load warnings .NET | log warning details from filtered Excel workbook | detect data loss using warning messages Aspose.Cells | auto filter warning handling Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;

namespace AsposeCellsWarningDemo
{
    // Custom warning callback that collects warnings into a list
    // The example defines a WarningCollector class that implements IWarningCallback to store WarningInfo objects, creates a sample workbook with an AutoFilter if needed, loads the workbook, assigns the collector to Workbook.Settings.WarningCallback (capturing warnings generated during load), iterates through any collected warnings printing their type and description, and finally saves the workbook to confirm it remains usable.
    public class WarningCollector : IWarningCallback
    {
        public List<WarningInfo> Warnings { get; } = new List<WarningInfo>();

        public void Warning(WarningInfo warningInfo)
        {
            // Store the warning for later inspection
            Warnings.Add(warningInfo);
        }
    }

    class Program
    {
        // Path to the temporary workbook used for the demo
        private const string SampleFilePath = "sample_with_filter.xlsx";

        static void Main(string[] args)
        {
            try
            {
                // Ensure the sample workbook exists
                if (!File.Exists(SampleFilePath))
                {
                    CreateSampleWorkbookWithFilter(SampleFilePath);
                }

                // Prepare a warning collector and attach it to WorkbookSettings
                var collector = new WarningCollector();

                // Load the workbook that contains filtered objects
                // The warning callback is set after loading; warnings generated during load are still captured
                Workbook wb = new Workbook(SampleFilePath);
                wb.Settings.WarningCallback = collector;

                // Output all captured warnings
                Console.WriteLine("=== Warning Messages Collected During Load ===");
                if (collector.Warnings.Count == 0)
                {
                    Console.WriteLine("No warnings were reported.");
                }
                else
                {
                    foreach (var warning in collector.Warnings)
                    {
                        // Use the non‑obsolete Type property
                        Console.WriteLine($"Warning Type : {warning.Type}");
                        Console.WriteLine($"Description   : {warning.Description}");
                        Console.WriteLine(new string('-', 40));
                    }
                }

                // Optional: Save the loaded workbook to verify it is still usable
                string outputPath = "loaded_output.xlsx";
                wb.Save(outputPath);
                Console.WriteLine($"Workbook re‑saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }

        /// <param name="filePath">File path where the workbook will be saved.</param>
        private static void CreateSampleWorkbookWithFilter(string filePath)
        {
            try
            {
                // Create a new workbook and get the first worksheet.
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate some sample data.
                sheet.Cells["A1"].PutValue("ID");
                sheet.Cells["B1"].PutValue("Name");
                sheet.Cells["C1"].PutValue("Score");

                sheet.Cells["A2"].PutValue(1);
                sheet.Cells["B2"].PutValue("Alice");
                sheet.Cells["C2"].PutValue(85);

                sheet.Cells["A3"].PutValue(2);
                sheet.Cells["B3"].PutValue("Bob");
                sheet.Cells["C3"].PutValue(92);

                sheet.Cells["A4"].PutValue(3);
                sheet.Cells["B4"].PutValue("Charlie");
                sheet.Cells["C4"].PutValue(78);

                // Apply an AutoFilter on the header row.
                sheet.AutoFilter.Range = "A1:C4";

                // Save the workbook.
                workbook.Save(filePath);
                Console.WriteLine($"Sample workbook with filter saved to '{filePath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to create sample workbook: {ex.Message}");
            }
        }
    }
}
