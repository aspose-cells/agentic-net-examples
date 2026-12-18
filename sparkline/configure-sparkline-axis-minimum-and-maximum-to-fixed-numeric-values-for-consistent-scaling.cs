// Title: Configuring fixed vertical axis minimum and maximum for line sparklines in Aspose.Cells using C#
// Common Searches: Aspose.Cells C# set sparkline vertical axis minimum value | how to define sparkline axis maximum in .NET Excel workbook | fixed scaling for line sparklines using Aspose.Cells API | C# example to control sparkline axis range programmatically | Aspose.Cells sparkline group vertical axis limits not available
// Tags: Aspose.Cells sparkline vertical axis scaling C# | line sparkline fixed min max Aspose.Cells | sparkline group axis range .NET | configure sparkline scaling programmatically | Excel sparkline axis limits Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;

namespace SparklineAxisScalingDemo
{
    // The sample creates a new workbook, populates three columns with data, adds a line sparkline group in cells E1:E10, assigns each sparkline its own row‑based data range, notes that the VerticalAxisMinimum and VerticalAxisMaximum properties are unavailable in the current Aspose.Cells version, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];

                // Populate sample data (10 rows × 3 columns)
                Cells cells = sheet.Cells;
                for (int row = 0; row < 10; row++)
                {
                    cells[row, 0].PutValue(row + 1);                 // Column A: 1..10
                    cells[row, 1].PutValue((row + 1) * 2);           // Column B: 2..20
                    cells[row, 2].PutValue(10 - row);                // Column C: 10..1
                }

                // Add a sparkline group (line sparkline) that will occupy cells E1..E10
                int groupIndex = sheet.SparklineGroups.Add(
                    0,                                 // 0 = line sparkline
                    "A1:C10",                          // initial source (will be overridden per sparkline)
                    false,                             // each sparkline uses its own source
                    CellArea.CreateCellArea("E1", "E10") // destination area
                );

                SparklineGroup sparklineGroup = sheet.SparklineGroups[groupIndex];

                // NOTE: Fixed vertical axis scaling properties are not available in the
                // version of Aspose.Cells used here. If supported, you could set:
                // sparklineGroup.VerticalAxisMinimum = 0;
                // sparklineGroup.VerticalAxisMaximum = 20;

                // Set the source range for each sparkline (one per row)
                for (int row = 0; row < 10; row++)
                {
                    // Use the updated Sparklines collection (SparklineCollection is obsolete)
                    Sparkline sparkline = sparklineGroup.Sparklines[row];
                    sparkline.DataRange = $"A{row + 1}:C{row + 1}";
                }

                // Ensure the output directory exists
                string outputPath = "SparklineAxisScalingDemo.xlsx";
                string outputDir = Path.GetDirectoryName(Path.GetFullPath(outputPath));
                if (!Directory.Exists(outputDir))
                {
                    Directory.CreateDirectory(outputDir);
                }

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                Console.WriteLine("Each sparkline now uses its own data range.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error: {ex.Message}");
            }
        }
    }
}
