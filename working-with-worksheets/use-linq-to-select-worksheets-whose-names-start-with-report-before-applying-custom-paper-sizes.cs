using System;
using System.IO;
using System.Linq;
using Aspose.Cells;

namespace AsposeCellsLinqPaperSizeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the input workbook. Change as needed.
            string inputPath = "input.xlsx";
            string outputPath = "output.xlsx";

            Workbook workbook;

            // Load existing workbook if it exists; otherwise create a new one with sample data.
            if (File.Exists(inputPath))
            {
                try
                {
                    workbook = new Workbook(inputPath);
                    Console.WriteLine($"Loaded workbook from \"{inputPath}\".");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to load workbook \"{inputPath}\": {ex.Message}");
                    return;
                }
            }
            else
            {
                // Create a new workbook with several worksheets for demonstration.
                workbook = new Workbook();

                // Default worksheet already exists; rename it.
                workbook.Worksheets[0].Name = "ReportJanuary";

                // Add additional worksheets.
                int idx = workbook.Worksheets.Add();
                workbook.Worksheets[idx].Name = "ReportFebruary";

                idx = workbook.Worksheets.Add();
                workbook.Worksheets[idx].Name = "DataSheet";

                idx = workbook.Worksheets.Add();
                workbook.Worksheets[idx].Name = "ReportSummary";

                // Populate some cells so the file is not empty.
                foreach (Worksheet ws in workbook.Worksheets)
                {
                    ws.Cells["A1"].PutValue($"This is worksheet \"{ws.Name}\"");
                }

                Console.WriteLine("Created a new workbook with sample worksheets.");
            }

            // Use LINQ to select worksheets whose names start with "Report" (case‑insensitive).
            var reportWorksheets = workbook.Worksheets
                                            .Cast<Worksheet>()
                                            .Where(ws => ws.Name.StartsWith("Report", StringComparison.OrdinalIgnoreCase))
                                            .ToList();

            if (!reportWorksheets.Any())
            {
                Console.WriteLine("No worksheets with names starting with \"Report\" were found.");
            }
            else
            {
                Console.WriteLine($"Found {reportWorksheets.Count} worksheet(s) starting with \"Report\":");
                foreach (var ws in reportWorksheets)
                {
                    Console.WriteLine($" - {ws.Name}");

                    // Apply a custom paper size. Here we use PaperA4 as an example.
                    // If a truly custom size is required, Aspose.Cells allows setting
                    // PageSetup.CustomPaperSize (width and height in points) – omitted for brevity.
                    ws.PageSetup.PaperSize = PaperSizeType.PaperA4;

                    // Optionally, you can also adjust orientation or margins.
                    ws.PageSetup.Orientation = PageOrientationType.Portrait;
                    ws.PageSetup.LeftMargin = 0.5;
                    ws.PageSetup.RightMargin = 0.5;
                    ws.PageSetup.TopMargin = 0.5;
                    ws.PageSetup.BottomMargin = 0.5;

                    Console.WriteLine($"   -> PaperSize set to A4, orientation set to Portrait.");
                }
            }

            // Save the modified workbook.
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to save workbook: {ex.Message}");
            }
        }
    }
}