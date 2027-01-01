// Title: How to set a cell’s horizontal alignment to Justify and enable text wrapping with Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# set cell justification and wrap text | C# apply TextAlignmentType.Justify and enable IsTextWrapped in Excel cell | auto fit row height after enabling text wrap using Aspose.Cells | wrap long string in a single Excel cell with justification via Aspose.Cells | set horizontal alignment to Justify and turn on text wrapping in Aspose.Cells .NET
// Tags: justify horizontal alignment Aspose.Cells | enable text wrap cell style Aspose.Cells | auto fit row after text wrap Aspose.Cells | TextAlignmentType.Justify C# example | wrap long text Excel cell Aspose.Cells

using System;
using Aspose.Cells;

// The example creates a workbook, writes a long string to cell B2, retrieves the cell's style, sets HorizontalAlignment to Justify, enables text wrapping, reapplies the style, auto‑fits the row height, and saves the file as JustifyWrap.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // Choose a cell and put a long text value
            Cell cell = cells["B2"];
            cell.PutValue("This is a long text that should be justified and wrapped within the cell. It demonstrates how to set horizontal alignment to justify and enable text wrapping using Aspose.Cells.");

            // Retrieve the cell's current style
            Style style = cell.GetStyle();

            // Set horizontal alignment to Justify
            style.HorizontalAlignment = TextAlignmentType.Justify;

            // Enable text wrapping
            style.IsTextWrapped = true;

            // Apply the modified style back to the cell
            cell.SetStyle(style);

            // Auto‑fit the row height so the wrapped text is fully visible
            worksheet.AutoFitRow(cell.Row);

            // Save the workbook
            string outputFile = "JustifyWrap.xlsx";
            workbook.Save(outputFile, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputFile}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
