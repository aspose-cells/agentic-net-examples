// Title: Apply a custom theme color to the borders of a cell range on the second worksheet using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set custom theme border color for a range on the second worksheet | how to apply thick RGB border to cells B2:D5 with Aspose.Cells | using StyleFlag to apply only borders to a range in Aspose.Cells .NET | create and style a range border with custom color in a second worksheet Aspose.Cells | C# Aspose.Cells example for custom border color on specific cell range
// Tags: custom theme border color Aspose.Cells C# | apply thick border to range second worksheet | StyleFlag borders only Aspose.Cells | create range B2:D5 border formatting | RGB border styling Aspose.Cells workbook

using System;
using System.Drawing;
using System.IO;
using Aspose.Cells;

namespace ApplyCustomThemeBorder
{
    // The C# program creates a new workbook, adds a second worksheet named "SecondSheet", defines the range B2:D5, builds a style with a thick border using a custom RGB color (0,112,192) for all sides, applies only the border style to that range via a StyleFlag, and saves the workbook as output.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the output workbook
            string outputPath = "output.xlsx";

            try
            {
                // Create a new workbook
                Workbook workbook = new Workbook();

                // Ensure there are at least two worksheets
                Worksheet sheet1 = workbook.Worksheets[0];
                sheet1.Name = "FirstSheet";

                // Add a second worksheet
                Worksheet sheet2 = workbook.Worksheets.Add("SecondSheet");

                // Populate some sample data in the second worksheet (optional)
                sheet2.Cells["A1"].PutValue("Sample Data");
                sheet2.Cells["B2"].PutValue("Border Test");
                sheet2.Cells["C3"].PutValue("Border Test");
                sheet2.Cells["D4"].PutValue("Border Test");

                // Define the range where the custom border will be applied (e.g., B2:D5)
                string rangeAddress = "B2:D5";

                // Use fully qualified Aspose.Cells.Range to avoid ambiguity with System.Range
                Aspose.Cells.Range range = sheet2.Cells.CreateRange(rangeAddress);

                // Create a new style object
                Style style = workbook.CreateStyle();

                // Define a custom color (using a theme-like accent color)
                Color customBorderColor = Color.FromArgb(0, 112, 192); // Example accent color

                // Set border line style for all four sides with the custom color
                style.SetBorder(BorderType.TopBorder, CellBorderType.Thick, customBorderColor);
                style.SetBorder(BorderType.BottomBorder, CellBorderType.Thick, customBorderColor);
                style.SetBorder(BorderType.LeftBorder, CellBorderType.Thick, customBorderColor);
                style.SetBorder(BorderType.RightBorder, CellBorderType.Thick, customBorderColor);

                // Apply only the border style to the range
                StyleFlag flag = new StyleFlag { Borders = true };
                range.ApplyStyle(style, flag);

                // Ensure the output directory exists
                string? directory = Path.GetDirectoryName(outputPath);
                if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                }

                // Save the workbook
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("Error: " + ex.Message);
            }
        }
    }
}
