// Title: Create a macro‑enabled XLSM workbook, merge cells F12:G12, and apply a thick black border using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# merge a range and set a thick border before saving as XLSM | How to add a thick black border to merged cells in a macro‑enabled Excel file with Aspose.Cells | C# code to create a macro‑enabled workbook, merge cells F12 to G12 and style borders | Saving a workbook with merged cells and custom border style as .xlsm using Aspose.Cells
// Tags: merge cells range Aspose.Cells C# | apply thick border style Aspose.Cells | save workbook as XLSM Aspose.Cells | create macro enabled workbook .NET | set cell borders CellBorderType.Thick

using System;
using System.Drawing;
using Aspose.Cells;

// The example creates a new workbook, merges the range F12:G12 on the first worksheet, defines a style with thick black borders on all sides, applies this style to the merged range, optionally adds text, and saves the file as a macro‑enabled XLSM document using Aspose.Cells for .NET.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new empty workbook
            Workbook workbook = new Workbook();

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];

            // Create a range for cells F12:G12 and merge them
            Aspose.Cells.Range mergeRange = worksheet.Cells.CreateRange("F12:G12");
            mergeRange.Merge();

            // Create a style with thick black borders on all sides
            Style thickBorderStyle = workbook.CreateStyle();
            thickBorderStyle.Borders[BorderType.TopBorder].LineStyle = CellBorderType.Thick;
            thickBorderStyle.Borders[BorderType.TopBorder].Color = Color.Black;
            thickBorderStyle.Borders[BorderType.BottomBorder].LineStyle = CellBorderType.Thick;
            thickBorderStyle.Borders[BorderType.BottomBorder].Color = Color.Black;
            thickBorderStyle.Borders[BorderType.LeftBorder].LineStyle = CellBorderType.Thick;
            thickBorderStyle.Borders[BorderType.LeftBorder].Color = Color.Black;
            thickBorderStyle.Borders[BorderType.RightBorder].LineStyle = CellBorderType.Thick;
            thickBorderStyle.Borders[BorderType.RightBorder].Color = Color.Black;

            // Apply the style to the merged range
            mergeRange.SetStyle(thickBorderStyle);

            // Optionally put some text into the merged cell
            worksheet.Cells["F12"].PutValue("Merged with Thick Border");

            // Save the workbook as a macro‑enabled XLSM file
            string outputPath = "MergedCell_ThickBorder.xlsm";
            workbook.Save(outputPath, SaveFormat.Xlsm);

            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
