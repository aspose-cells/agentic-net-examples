using System;
using Aspose.Cells;
using System.Drawing;
using AsposeRange = Aspose.Cells.Range;

namespace AsposeCellsUnionRangeDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate sample data for the first range (A1:C3)
                worksheet.Cells["A1"].PutValue("R1C1");
                worksheet.Cells["B1"].PutValue("R1C2");
                worksheet.Cells["C1"].PutValue("R1C3");
                worksheet.Cells["A2"].PutValue("R2C1");
                worksheet.Cells["B2"].PutValue("R2C2");
                worksheet.Cells["C2"].PutValue("R2C3");
                worksheet.Cells["A3"].PutValue("R3C1");
                worksheet.Cells["B3"].PutValue("R3C2");
                worksheet.Cells["C3"].PutValue("R3C3");

                // Populate sample data for the second range (A5:C7)
                worksheet.Cells["A5"].PutValue("R5C1");
                worksheet.Cells["B5"].PutValue("R5C2");
                worksheet.Cells["C5"].PutValue("R5C3");
                worksheet.Cells["A6"].PutValue("R6C1");
                worksheet.Cells["B6"].PutValue("R6C2");
                worksheet.Cells["C6"].PutValue("R6C3");
                worksheet.Cells["A7"].PutValue("R7C1");
                worksheet.Cells["B7"].PutValue("R7C2");
                worksheet.Cells["C7"].PutValue("R7C3");

                // Create two separate Range objects
                AsposeRange range1 = worksheet.Cells.CreateRange("A1:C3");
                AsposeRange range2 = worksheet.Cells.CreateRange("A5:C7");

                // Perform Union operation using the UnionRanges method
                UnionRange unionRange = range1.UnionRanges(new AsposeRange[] { range1, range2 });

                // Optional: Apply a visual style to the union range so it is visible in the saved file
                Style unionStyle = workbook.CreateStyle();
                unionStyle.ForegroundColor = Color.LightGreen;
                unionStyle.Pattern = BackgroundType.Solid;
                unionRange.ApplyStyle(unionStyle, new StyleFlag { All = true });

                // Iterate through the resulting UnionRange collection and output cell addresses and values
                Console.WriteLine("Iterating through the union range cells:");
                foreach (Cell cell in unionRange)
                {
                    string value = cell.Value != null ? cell.Value.ToString() : "<empty>";
                    Console.WriteLine($"{cell.Name}: {value}");
                }

                // Save the workbook to demonstrate the result
                string outputPath = "UnionRangeResult.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the union range:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}