using System;
using System.IO;
using System.Text;
using Aspose.Cells;
using Aspose.Cells.Drawing;

namespace ShapeReportGenerator
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                const string inputPath = "input.xlsx";
                const string outputPath = "output.xlsx";

                // Verify that the input file exists to avoid FileNotFoundException
                if (!File.Exists(inputPath))
                {
                    Console.WriteLine($"Input file not found: {Path.GetFullPath(inputPath)}");
                    return;
                }

                // Load the source workbook
                Workbook workbook = new Workbook(inputPath);

                // Add a new worksheet for the summary report
                int summaryIndex = workbook.Worksheets.Add();
                Worksheet summarySheet = workbook.Worksheets[summaryIndex];
                summarySheet.Name = "Shape Summary";

                // Write header row
                summarySheet.Cells["A1"].PutValue("Worksheet");
                summarySheet.Cells["B1"].PutValue("Shape Name");
                summarySheet.Cells["C1"].PutValue("Shape Type");
                summarySheet.Cells["D1"].PutValue("Top");
                summarySheet.Cells["E1"].PutValue("Left");
                summarySheet.Cells["F1"].PutValue("Width");
                summarySheet.Cells["G1"].PutValue("Height");
                summarySheet.Cells["H1"].PutValue("Adjustments");

                int currentRow = 1; // Zero‑based index; row 1 corresponds to Excel row 2

                // Iterate through all worksheets except the summary sheet
                for (int i = 0; i < workbook.Worksheets.Count; i++)
                {
                    if (i == summaryIndex) continue; // Skip the summary worksheet

                    Worksheet sheet = workbook.Worksheets[i];

                    // Iterate through all shapes on the current worksheet
                    foreach (Shape shape in sheet.Shapes)
                    {
                        // Adjustments are not available in this version; leave empty
                        string adjustments = string.Empty;

                        // Write shape information to the summary sheet
                        summarySheet.Cells[currentRow, 0].PutValue(sheet.Name);                     // Worksheet name
                        summarySheet.Cells[currentRow, 1].PutValue(shape.Name);                    // Shape name
                        summarySheet.Cells[currentRow, 2].PutValue(shape.Type.ToString());        // Shape type
                        summarySheet.Cells[currentRow, 3].PutValue(shape.Top);                     // Top position
                        summarySheet.Cells[currentRow, 4].PutValue(shape.Left);                    // Left position
                        summarySheet.Cells[currentRow, 5].PutValue(shape.Width);                   // Width
                        summarySheet.Cells[currentRow, 6].PutValue(shape.Height);                  // Height
                        summarySheet.Cells[currentRow, 7].PutValue(adjustments);                   // Adjustments

                        currentRow++;
                    }
                }

                // Save the workbook with the new summary sheet
                workbook.Save(outputPath);
                Console.WriteLine($"Shape summary saved to: {Path.GetFullPath(outputPath)}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}