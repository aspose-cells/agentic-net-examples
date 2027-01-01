// Title: Copy rows between worksheets and auto‑fit destination row heights using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# copy rows from source sheet to target sheet preserving row height | How to copy rows and keep row heights in an Excel file with Aspose.Cells .NET | C# Aspose.Cells copy rows and set matching row heights in destination worksheet | Using Cells.CopyRows to duplicate rows and maintain row height in Aspose.Cells | Auto‑fit copied rows to original heights with Aspose.Cells for .NET
// Tags: Cells.CopyRows overload Aspose.Cells | duplicate worksheet rows Aspose.Cells | match source row height Aspose.Cells | programmatic row height adjustment C# | auto‑fit rows after copy Aspose.Cells | Excel row height copy Aspose.Cells

using System;
using Aspose.Cells;

// The example creates a workbook with a source worksheet containing five rows with distinct heights, adds a destination worksheet, copies the rows using Cells.CopyRows, then iterates to set each destination row's height to exactly match the corresponding source row, and finally saves the workbook as an XLSX file.
class Program
{
    static void Main()
    {
        try
        {
            // -----------------------------------------------------------------
            // 1. Create a workbook with a source worksheet containing sample data
            //    and set different row heights to demonstrate the copying.
            // -----------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sourceSheet = workbook.Worksheets[0];
            sourceSheet.Name = "Source";

            // Populate 5 rows with sample values and assign distinct heights
            for (int r = 0; r < 5; r++)
            {
                sourceSheet.Cells[r, 0].PutValue($"Row {r + 1}");
                sourceSheet.Cells[r, 1].PutValue(r * 10);
                // Example heights: 15, 20, 25, 30, 35 points
                sourceSheet.Cells.SetRowHeight(r, 15 + r * 5);
            }

            // -----------------------------------------------------------------
            // 2. Add a destination worksheet where rows will be copied to.
            // -----------------------------------------------------------------
            Worksheet destSheet = workbook.Worksheets.Add("Destination");

            // Define the range of rows to copy
            int sourceStartRow = 0;   // first row in source (zero‑based)
            int destStartRow   = 0;   // first row in destination
            int rowsToCopy     = 5;   // number of rows to copy

            // -----------------------------------------------------------------
            // 3. Copy rows from source worksheet to destination worksheet.
            //    Use the correct overload: destination Cells.CopyRows(source Cells, ...).
            // -----------------------------------------------------------------
            destSheet.Cells.CopyRows(sourceSheet.Cells, sourceStartRow, destStartRow, rowsToCopy);

            // -----------------------------------------------------------------
            // 4. Adjust the destination rows so their heights exactly match the
            //    source rows.
            // -----------------------------------------------------------------
            for (int i = 0; i < rowsToCopy; i++)
            {
                double srcHeight = sourceSheet.Cells.GetRowHeight(sourceStartRow + i);
                destSheet.Cells.SetRowHeight(destStartRow + i, srcHeight);
            }

            // -----------------------------------------------------------------
            // 5. Save the workbook to verify the result.
            // -----------------------------------------------------------------
            string outputPath = "CopyRowsAutoFit.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Rows copied and heights matched. Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }
}
