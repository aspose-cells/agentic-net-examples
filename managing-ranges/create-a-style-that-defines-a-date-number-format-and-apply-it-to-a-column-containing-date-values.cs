// Title: Apply a built‑in date number format style to a whole column using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# apply built‑in date format to an entire column | Set column‑wide date format mm/dd/yyyy using Aspose.Cells style flag | Create a style with number format ID 14 and apply to column in Aspose.Cells .NET | How to use StyleFlag to format dates in a column with Aspose.Cells | Apply date number format to column A in a new workbook using Aspose.Cells C#
// Tags: Aspose.Cells column number format styling | Excel built‑in date format code 14 Aspose.Cells | StyleFlag NumberFormat attribute usage | C# style creation for date cells Aspose.Cells | ApplyStyle to worksheet column Aspose.Cells

using System;
using Aspose.Cells;

// The example creates a new workbook, writes several DateTime values into column A, defines a style using the built‑in Excel date format code 14 (mm/dd/yyyy), configures a StyleFlag to apply only the number format, applies the style to the entire first column, and saves the workbook as DateColumnStyle.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook.
            Workbook workbook = new Workbook();

            // Access the first worksheet.
            Worksheet worksheet = workbook.Worksheets[0];

            // Populate column A (index 0) with sample date values.
            DateTime[] sampleDates = new DateTime[]
            {
                new DateTime(2023, 1, 15),
                new DateTime(2023, 2, 20),
                new DateTime(2023, 3, 25),
                new DateTime(2023, 4, 30),
                DateTime.Today
            };

            for (int row = 0; row < sampleDates.Length; row++)
            {
                // Put a DateTime value into the cell.
                worksheet.Cells[row, 0].PutValue(sampleDates[row]);
            }

            // Create a style that defines a date number format.
            Style dateStyle = workbook.CreateStyle();

            // Use built‑in date format ID 14 (mm/dd/yyyy). 
            // You could also use a custom format, e.g., dateStyle.Custom = "dd‑MM‑yyyy";
            dateStyle.Number = 14;

            // Prepare a StyleFlag to indicate which style attributes should be applied.
            StyleFlag flag = new StyleFlag();
            flag.NumberFormat = true; // Apply only the number format.

            // Apply the style to the entire column A.
            worksheet.Cells.Columns[0].ApplyStyle(dateStyle, flag);

            // Save the workbook to a file.
            string outputFile = "DateColumnStyle.xlsx";
            workbook.Save(outputFile, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook successfully saved to '{outputFile}'.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
