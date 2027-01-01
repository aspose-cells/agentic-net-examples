// Title: Add a line sparkline group to an existing Excel workbook with Aspose.Cells for C#
// Common Searches: C# load existing .xlsx and insert line sparklines using Aspose.Cells | Aspose.Cells define sparkline destination range F1:F4 in C# code | create sparkline group from A1:D4 range with Aspose.Cells .NET example | set high and low point colors for sparklines in Aspose.Cells C# | save workbook after adding sparklines with Aspose.Cells in C#
// Tags: add line sparkline Aspose.Cells C# | create sparkline group from range Aspose.Cells | define sparkline destination cells Aspose.Cells | customize sparkline high low colors Aspose.Cells | save workbook with sparkline Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;
using Aspose.Cells.Charts;
using System.Drawing;

namespace SparklineDemo
{
    // The sample program loads an existing Excel file (or creates one if missing), populates sample data, defines a destination area (F1:F4), adds a line sparkline group based on the source range A1:D4, customizes high/low point colors and line weight, and saves the workbook as output_sparkline.xlsx while handling errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Determine input and output file paths
            string inputPath = args.Length > 0 ? args[0] : "input.xlsx";
            string outputPath = "output_sparkline.xlsx";

            try
            {
                // Ensure the input workbook exists; if not, create a simple one with sample data
                if (!File.Exists(inputPath))
                {
                    CreateSampleWorkbook(inputPath);
                    Console.WriteLine($"Sample workbook created at '{inputPath}'.");
                }

                // Load the existing workbook
                Workbook workbook = new Workbook(inputPath);
                Worksheet sheet = workbook.Worksheets[0];

                // Populate some data if the sheet is empty (optional safety check)
                if (sheet.Cells.MaxDataRow < 0 || sheet.Cells.MaxDataColumn < 0)
                {
                    PopulateSampleData(sheet);
                    Console.WriteLine("Sample data populated in the worksheet.");
                }

                // Define the destination area for the sparkline (single column where sparklines will appear)
                // Here we place sparklines in column F (index 5) rows 1‑4
                CellArea destination = CellArea.CreateCellArea("F1", "F4");

                // Add a sparkline group:
                //   SparklineType.Line – line sparkline
                //   Data range – A1:D4 (the source data)
                //   isVertical = false – data plotted horizontally
                //   destination – where the sparkline cells will be placed
                int groupIndex = sheet.SparklineGroups.Add(
                    SparklineType.Line,
                    "A1:D4",
                    false,
                    destination);

                SparklineGroup group = sheet.SparklineGroups[groupIndex];

                // Optionally add individual sparklines (the Add method of SparklineGroup adds a sparkline at a specific cell)
                // In this example the group already creates sparklines for each row in the destination area,
                // so an explicit call is not required. The following line demonstrates the API usage:
                // group.Sparklines.Add(sheet.Name + "!A1:D4", 0, 5); // row 0, column 5 (F1)

                // Customize the sparkline group appearance
                group.ShowHighPoint = true;
                group.ShowLowPoint = true;
                group.HighPointColor.Color = Color.Green;
                group.LowPointColor.Color = Color.Red;
                group.LineWeight = 1.0; // points

                // Save the workbook with the new sparkline
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook with sparkline saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine("An error occurred while processing the workbook:");
                Console.Error.WriteLine(ex.Message);
                Console.Error.WriteLine(ex.StackTrace);
            }
        }

        private static void CreateSampleWorkbook(string path)
        {
            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Fill A1:D4 with sample numbers
            int value = 1;
            for (int row = 0; row < 4; row++)
            {
                for (int col = 0; col < 4; col++)
                {
                    ws.Cells[row, col].PutValue(value++);
                }
            }

            wb.Save(path, SaveFormat.Xlsx);
        }

        /// <summary>
        /// Populates the first worksheet with a 4x4 numeric table if it is empty.
        /// </summary>
        private static void PopulateSampleData(Worksheet sheet)
        {
            int value = 1;
            for (int row = 0; row < 4; row++)
            {
                for (int col = 0; col < 4; col++)
                {
                    sheet.Cells[row, col].PutValue(value++);
                }
            }
        }
    }
}
