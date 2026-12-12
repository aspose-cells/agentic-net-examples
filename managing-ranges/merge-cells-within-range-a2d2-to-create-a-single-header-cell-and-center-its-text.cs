// Title: How to merge cells A2:D2 into a single header and center its text with Aspose.Cells for .NET
// Common Searches: C# Aspose.Cells merge range A2:D2 and center header text | Create a merged header row in Excel using Aspose.Cells .NET | Set horizontal and vertical alignment for merged cells with Aspose.Cells C# | AutoFit row after merging cells in Aspose.Cells workbook | Load or create workbook then merge cells and apply style Aspose.Cells
// Tags: merge cells A2:D2 Aspose.Cells .NET | centered merged header cell style C# | auto‑fit row height after range merge Aspose | apply horizontal vertical alignment to cell Aspose.Cells | header range creation worksheet Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example loads or creates a workbook, merges cells A2:D2 on the first worksheet, inserts a header text, applies both horizontal and vertical centering, auto‑fits the row height, and saves the result as MergedHeader.xlsx using Aspose.Cells for .NET.
class Program
{
    static void Main(string[] args)
    {
        try
        {
            // Load existing workbook if path provided and file exists; otherwise create new
            Workbook workbook;
            if (args.Length > 0 && File.Exists(args[0]))
            {
                workbook = new Workbook(args[0]);
                Console.WriteLine($"Loaded workbook from \"{args[0]}\".");
            }
            else
            {
                workbook = new Workbook();
                Console.WriteLine("Created a new workbook.");
            }

            // Access the first worksheet
            Worksheet worksheet = workbook.Worksheets[0];
            worksheet.Name = "Sheet1";

            // Explicitly use Aspose.Cells.Range to avoid conflict with System.Range
            Aspose.Cells.Range headerRange = worksheet.Cells.CreateRange("A2", "D2");
            headerRange.Merge(); // Merge cells A2:D2
            Console.WriteLine("Merged cells A2:D2.");

            // Insert header text into the merged cell
            Cell headerCell = worksheet.Cells["A2"];
            headerCell.PutValue("Header Text");
            Console.WriteLine("Inserted header text.");

            // Center the text horizontally and vertically
            Style style = headerCell.GetStyle();
            style.HorizontalAlignment = TextAlignmentType.Center;
            style.VerticalAlignment = TextAlignmentType.Center;
            headerCell.SetStyle(style);
            Console.WriteLine("Applied center alignment to the header cell.");

            // Auto‑fit the row height for better appearance (row index 1 = row 2)
            worksheet.AutoFitRow(1);

            // Save the workbook
            string outputPath = "MergedHeader.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved as \"{outputPath}\".");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"Error: {ex.Message}");
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
