// Title: Capture and Log Font Substitution Warnings After Saving a Workbook with Aspose.Cells for .NET
// Common Searches: how to use IWarningCallback to get font substitution messages in Aspose.Cells C# | retrieve missing font warnings after saving an Excel file with Aspose.Cells .NET | log Aspose.Cells workbook warnings to console in a .NET application | detect font substitution warnings when saving a workbook as XLSX using Aspose.Cells | capture warning info collection from Aspose.Cells warning callback
// Tags: Aspose.Cells IWarningCallback implementation | font substitution warning handling in .NET Excel generation | collect WarningInfo objects after workbook.Save | log Aspose.Cells warnings to console | detect missing fonts with Aspose.Cells SaveFormat.Xlsx

using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace AsposeCellsWarningDemo
{
    // Demonstrates how to register a custom IWarningCallback, apply a style with a non‑existent font, save the workbook, and then iterate the captured WarningInfo collection to identify and log ExceptionType.FontSubstitution messages.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Output file path
                string outputPath = "FontSubstitutionDemo.xlsx";

                // Create a new workbook instance
                Workbook workbook = new Workbook();

                // Collect warnings emitted during processing
                List<WarningInfo> capturedWarnings = new List<WarningInfo>();

                // Assign a warning callback to capture warnings as they occur
                workbook.Settings.WarningCallback = new ConsoleWarningCallback(capturedWarnings);

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];

                // Put sample text into a cell
                Cell cell = sheet.Cells["A1"];
                cell.PutValue("Sample text with a missing font");

                // Create a style that uses a font that does not exist on the system
                Style missingFontStyle = workbook.CreateStyle();
                missingFontStyle.Font.Name = "NonExistentFont";
                missingFontStyle.Font.Size = 12;

                // Apply the style to the cell
                cell.SetStyle(missingFontStyle);

                // Save the workbook – this operation may trigger font substitution warnings
                workbook.Save(outputPath, SaveFormat.Xlsx);

                // After saving, inspect the captured warnings for font substitution warnings
                Console.WriteLine("\n--- Font Substitution Warnings ---");
                bool foundFontWarning = false;
                foreach (WarningInfo warning in capturedWarnings)
                {
                    if (warning.Type == ExceptionType.FontSubstitution)
                    {
                        foundFontWarning = true;
                        Console.WriteLine($"Warning: {warning.Description}");
                    }
                }

                if (!foundFontWarning)
                {
                    Console.WriteLine("No font substitution warnings were generated.");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }

        // Simple implementation of IWarningCallback that logs warnings to the console
        private class ConsoleWarningCallback : IWarningCallback
        {
            private readonly List<WarningInfo> _warnings;

            public ConsoleWarningCallback(List<WarningInfo> warnings)
            {
                _warnings = warnings ?? new List<WarningInfo>();
            }

            public void Warning(WarningInfo warningInfo)
            {
                Console.WriteLine($"[Callback] Type: {warningInfo.Type}, Description: {warningInfo.Description}");
                _warnings.Add(warningInfo);
            }
        }
    }
}
