using System;
using System.Drawing;
using Aspose.Cells;

namespace ApplyHeaderStyleExample
{
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output Excel file
            string outputPath = "StyledHeader.xlsx";

            // Create a new workbook (or you could load an existing one)
            Workbook workbook = new Workbook();

            // Get the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate some sample data for demonstration
            Cells cells = worksheet.Cells;
            cells["A1"].PutValue("ID");
            cells["B1"].PutValue("Name");
            cells["C1"].PutValue("Quantity");
            cells["A2"].PutValue(1);
            cells["B2"].PutValue("Apple");
            cells["C2"].PutValue(50);
            cells["A3"].PutValue(2);
            cells["B3"].PutValue("Banana");
            cells["C3"].PutValue(30);

            // ------------------------------------------------------------
            // 1. Create a predefined style for the header row
            // ------------------------------------------------------------
            // Aspose.Cells does not have a named "Header" style, but we can
            // create a style that mimics a typical header: bold font,
            // centered alignment, and a light gray background.
            Style headerStyle = workbook.CreateStyle();

            // Font settings
            headerStyle.Font.IsBold = true;
            headerStyle.Font.Color = Color.Black;
            headerStyle.Font.Size = 12;

            // Alignment settings
            headerStyle.HorizontalAlignment = TextAlignmentType.Center;
            headerStyle.VerticalAlignment = TextAlignmentType.Center;

            // Background color (light gray)
            headerStyle.Pattern = BackgroundType.Solid;
            headerStyle.ForegroundColor = Color.LightGray;

            // ------------------------------------------------------------
            // 2. Apply the style to the header row (row index 0)
            // ------------------------------------------------------------
            // The StyleFlag tells Aspose.Cells which parts of the style
            // should be applied. Setting All = true applies every attribute.
            StyleFlag flag = new StyleFlag { All = true };
            cells.Rows[0].ApplyStyle(headerStyle, flag);

            // Optionally, adjust the row height to better display the header
            cells.Rows[0].Height = 20;

            // ------------------------------------------------------------
            // 3. Save the workbook
            // ------------------------------------------------------------
            try
            {
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error while saving the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}