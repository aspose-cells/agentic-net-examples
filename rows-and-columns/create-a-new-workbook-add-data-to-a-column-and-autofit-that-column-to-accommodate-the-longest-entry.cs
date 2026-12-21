// Title: Create a new workbook, write string values to column A, and auto‑fit the column width with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells add data to a column and auto‑fit column width | How to use Worksheet.AutoFitColumn after inserting rows in Aspose.Cells | Aspose.Cells .NET example for auto‑sizing a column based on longest string | Saving an Excel file with auto‑fitted columns using Aspose.Cells C# | Populate column A with an array and adjust column width automatically in Aspose.Cells
// Tags: auto-fit column Aspose.Cells C# | populate column with string array Aspose.Cells | Worksheet.AutoFitColumn method | save workbook as xlsx Aspose.Cells | create workbook and adjust column width Aspose.Cells

using System;
using Aspose.Cells;

// The sample creates a new Workbook, accesses the first Worksheet, writes a string array into column A, calls Worksheet.AutoFitColumn(0) to resize the column based on the longest entry, and saves the file as AutoFitColumnDemo.xlsx, with exception handling for robustness.
class Program
{
    static void Main()
    {
        try
        {
            // 1. Create a new workbook.
            Workbook workbook = new Workbook();

            // 2. Get the first worksheet.
            Worksheet worksheet = workbook.Worksheets[0];

            // 3. Get the Cells collection.
            Cells cells = worksheet.Cells;

            // 4. Add sample data to column A (zero‑based column index 0).
            string[] columnData = new string[]
            {
                "Apple",
                "Banana",
                "Cherry",
                "Dragonfruit is a very long fruit name that should expand the column width",
                "Elderberry"
            };

            for (int row = 0; row < columnData.Length; row++)
            {
                // Cells[row, column] – row and column are zero based.
                cells[row, 0].PutValue(columnData[row]);
            }

            // 5. Auto‑fit column A (index 0) to the longest entry.
            worksheet.AutoFitColumn(0);

            // 6. Save the workbook to disk.
            const string outputFile = "AutoFitColumnDemo.xlsx";
            workbook.Save(outputFile, SaveFormat.Xlsx);

            Console.WriteLine($"Workbook successfully created and saved as '{outputFile}'.");
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine($"An error occurred: {ex.Message}");
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
