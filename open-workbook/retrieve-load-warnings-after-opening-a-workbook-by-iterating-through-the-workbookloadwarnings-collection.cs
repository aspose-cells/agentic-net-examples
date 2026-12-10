// Title: Retrieve and display workbook load warnings after opening an Excel file using Aspose.Cells for .NET (C#)
// Common Searches: C# how to capture load warnings when loading an Excel workbook with Aspose.Cells | Aspose.Cells warning callback example for retrieving load warnings in .NET | iterate over Workbook.LoadWarnings to list warnings after opening a file | retrieve warning type and description from Aspose.Cells load process | sample code to handle load warnings using LoadOptions and IWarningCallback in C#
// Tags: Aspose.Cells warning callback implementation | Workbook load warning enumeration | C# LoadOptions IWarningCallback usage | Excel file load warning analysis | Aspose.Cells warning collection processing | retrieve warning details Aspose.Cells

using System;
using System.Collections.Generic;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace LoadWarningsDemo
{
    // The example creates a sample XLSX that triggers a load warning, sets up LoadOptions with a custom IWarningCallback (WarningCollector) to capture warnings, loads the workbook, and then iterates the collected WarningInfo objects to output each warning's type and description.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the Excel file to be loaded.
            string filePath = "sample.xlsx";

            // Ensure the file exists; if not, create a simple workbook that will generate a load warning.
            if (!File.Exists(filePath))
            {
                try
                {
                    CreateSampleFile(filePath);
                    Console.WriteLine($"Created sample file at '{Path.GetFullPath(filePath)}'.");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Error creating sample file: {ex.Message}");
                    return;
                }
            }

            // Prepare load options with a warning callback to capture load warnings.
            var loadOptions = new LoadOptions(LoadFormat.Xlsx);
            var warningCollector = new WarningCollector();
            loadOptions.WarningCallback = warningCollector;

            try
            {
                // Load the workbook using the load options.
                Workbook workbook = new Workbook(filePath, loadOptions);

                // Check if any warnings were recorded during loading.
                if (warningCollector.Warnings.Count > 0)
                {
                    Console.WriteLine($"Load warnings for file '{filePath}':");
                    foreach (WarningInfo warning in warningCollector.Warnings)
                    {
                        // Use the current API properties.
                        Console.WriteLine($"- Type: {warning.Type}");
                        Console.WriteLine($"  Description: {warning.Description}");
                        Console.WriteLine();
                    }
                }
                else
                {
                    Console.WriteLine($"No load warnings were generated while opening '{filePath}'.");
                }
            }
            catch (Exception ex)
            {
                // Any exception while loading the workbook is reported here.
                Console.WriteLine($"Error loading workbook: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
        }

        /// <param name="path">The file path where the sample XLSX will be saved.</param>
        private static void CreateSampleFile(string path)
        {
            // Create a new workbook with a single worksheet.
            Workbook wb = new Workbook();

            // Add some data.
            Worksheet sheet = wb.Worksheets[0];
            sheet.Cells["A1"].PutValue("Header1");
            sheet.Cells["B1"].PutValue("Header2");
            sheet.Cells["A2"].PutValue(10);
            sheet.Cells["B2"].PutValue(20);

            // Add a simple chart (charts are not representable in CSV).
            int chartIndex = sheet.Charts.Add(ChartType.Column, 5, 0, 15, 5);
            Chart chart = sheet.Charts[chartIndex];
            chart.NSeries.Add("A2:B2", true);

            // Save as CSV – this discards the chart but the format will cause a warning when reloaded as XLSX.
            string tempCsv = Path.ChangeExtension(Path.GetTempFileName(), ".csv");
            wb.Save(tempCsv, SaveFormat.Csv);

            // Load the CSV back as a workbook (this will generate a load warning about the missing chart).
            Workbook loadedCsv = new Workbook(tempCsv);

            // Save the loaded workbook as XLSX to the requested path.
            loadedCsv.Save(path, SaveFormat.Xlsx);

            // Clean up temporary CSV.
            if (File.Exists(tempCsv))
                File.Delete(tempCsv);
        }

        private class WarningCollector : IWarningCallback
        {
            public List<WarningInfo> Warnings { get; } = new List<WarningInfo>();

            public void Warning(WarningInfo warningInfo)
            {
                // Store the warning information for later inspection.
                Warnings.Add(warningInfo);
            }
        }
    }
}
