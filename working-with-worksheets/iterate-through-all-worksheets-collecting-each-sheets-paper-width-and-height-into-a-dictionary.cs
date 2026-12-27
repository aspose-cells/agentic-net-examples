using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace WorksheetPaperSizeCollector
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the Excel file. Use first command‑line argument if supplied, otherwise default.
            string workbookPath = args.Length > 0 ? args[0] : "input.xlsx";

            if (!System.IO.File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: File not found – {workbookPath}");
                return;
            }

            try
            {
                // Load the workbook.
                Workbook workbook = new Workbook(workbookPath);

                // Dictionary to hold sheet name -> (paper width, paper height).
                // Width and height are expressed in points (the unit used by Aspose.Cells PageSetup).
                Dictionary<string, Tuple<double, double>> sheetPaperSizes = new Dictionary<string, Tuple<double, double>>();

                // Iterate through all worksheets.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Access the PageSetup object for the current worksheet.
                    PageSetup pageSetup = sheet.PageSetup;

                    // PaperWidth and PaperHeight are double values representing the size in points.
                    // If the properties are not set explicitly, they return the default values for the selected PaperSize.
                    double width = pageSetup.PaperWidth;
                    double height = pageSetup.PaperHeight;

                    sheetPaperSizes[sheet.Name] = Tuple.Create(width, height);
                }

                // Output the collected information.
                Console.WriteLine("Worksheet Paper Sizes (Width x Height in points):");
                foreach (var kvp in sheetPaperSizes)
                {
                    Console.WriteLine($"- {kvp.Key}: {kvp.Value.Item1} x {kvp.Value.Item2}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An exception occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}