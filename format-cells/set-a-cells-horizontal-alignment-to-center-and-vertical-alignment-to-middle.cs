// Title: How to center text horizontally and vertically in a specific Excel cell using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# set cell horizontal alignment to center and vertical alignment to middle | C# example of using StyleFlag to align Excel cell content both ways with Aspose.Cells | Center text in cell B2 using Aspose.Cells .NET API | Apply combined horizontal and vertical alignment to a single cell in Aspose.Cells | How to use Aspose.Cells style to center Excel cell content in C#
// Tags: Aspose.Cells set cell alignment C# | horizontal vertical alignment style Aspose.Cells | StyleFlag alignment application .NET | center Excel cell content using Aspose.Cells | C# save workbook with aligned cell Xlsx

using System;
using Aspose.Cells;

// The example creates a workbook, writes text to cell B2, defines a style with both horizontal and vertical alignment set to Center, applies it via a StyleFlag, and saves the file as AlignedCell.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook and get the first worksheet
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];

            // Choose a cell (e.g., B2) and put some text into it
            Cell cell = worksheet.Cells["B2"];
            cell.PutValue("Centered Text");

            // Create a style and set horizontal and vertical alignment to center
            Style style = workbook.CreateStyle();
            style.HorizontalAlignment = TextAlignmentType.Center;
            style.VerticalAlignment = TextAlignmentType.Center;

            // Define which style attributes to apply
            StyleFlag flag = new StyleFlag();
            flag.HorizontalAlignment = true;
            flag.VerticalAlignment = true;

            // Apply the style to the cell
            cell.SetStyle(style, flag);

            // Save the workbook to a file
            string outputPath = "AlignedCell.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Cell alignment set successfully. Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
