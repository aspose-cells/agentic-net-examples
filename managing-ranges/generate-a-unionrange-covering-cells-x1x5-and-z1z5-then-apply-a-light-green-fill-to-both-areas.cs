using System;
using System.Drawing;
using Aspose.Cells;

namespace UnionRangeExample
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Create a UnionRange that covers X1:X5 and Z1:Z5 on the first sheet (index 0)
                UnionRange unionRange = workbook.Worksheets.CreateUnionRange("X1:X5,Z1:Z5", 0);

                // Define a light green fill style
                Style greenStyle = workbook.CreateStyle();
                greenStyle.Pattern = BackgroundType.Solid;
                greenStyle.ForegroundColor = Color.LightGreen;

                // Apply the style to the entire union range
                unionRange.ApplyStyle(greenStyle, new StyleFlag { All = true });

                // Optional: give the union range a name for easier reference
                unionRange.Name = "GreenUnion";

                // Save the workbook
                string outputPath = "UnionRangeLightGreen.xlsx";
                workbook.Save(outputPath);

                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}