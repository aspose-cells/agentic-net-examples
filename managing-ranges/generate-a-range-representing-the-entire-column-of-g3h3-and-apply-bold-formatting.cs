// Title: How to bold entire columns G and H in an Excel file using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set bold font for whole columns G and H | Create range G:H and apply style with Aspose.Cells .NET | Apply bold formatting to multiple columns using Aspose.Cells in C# | Worksheet.Cells.CreateRange bold style example C# | How to format entire columns as bold with Aspose.Cells API | Save Excel workbook after applying column style Aspose.Cells C#
// Tags: bold column formatting Aspose.Cells C# | create range G:H worksheet.Cells | apply style flag all Aspose.Cells | format entire columns Excel .NET | save workbook after column styling Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example creates a new workbook, defines a range covering columns G and H with worksheet.Cells.CreateRange("G:H"), builds a bold font style, sets a StyleFlag with All=true, applies the style to the range, adds sample data, and saves the file as BoldColumns_G_H.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Create a range that represents the entire columns G and H
            // The address "G:H" selects all rows in columns G and H
            Aspose.Cells.Range columnRange = worksheet.Cells.CreateRange("G:H");

            // Create a style and set the font to bold
            Style boldStyle = workbook.CreateStyle();
            boldStyle.Font.IsBold = true;

            // Define a StyleFlag to apply all style attributes
            StyleFlag flag = new StyleFlag { All = true };

            // Apply the bold style to the entire column range
            columnRange.ApplyStyle(boldStyle, flag);

            // Optionally, put some sample data to visualize the formatting
            worksheet.Cells["G1"].PutValue("Header G");
            worksheet.Cells["H1"].PutValue("Header H");
            worksheet.Cells["G2"].PutValue("Data G2");
            worksheet.Cells["H2"].PutValue("Data H2");

            // Define output file path
            string outputPath = "BoldColumns_G_H.xlsx";

            // Save the workbook
            workbook.Save(outputPath);

            Console.WriteLine($"Workbook saved with bold formatting applied to columns G and H: {Path.GetFullPath(outputPath)}");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }
}
