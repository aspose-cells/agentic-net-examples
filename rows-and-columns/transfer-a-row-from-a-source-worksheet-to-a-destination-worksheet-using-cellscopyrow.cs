// Title: Copy rows between worksheets in an Excel file using Aspose.Cells Cells.CopyRow with C#
// Common Searches: Aspose.Cells C# copy a row from one worksheet to another | How to use Cells.CopyRow to transfer rows in a .NET Excel workbook | Example of copying multiple rows between sheets with Aspose.Cells for .NET | C# code to duplicate header and data rows to another worksheet using Aspose.Cells | Copy rows from source sheet to destination sheet in Aspose.Cells without loops
// Tags: Aspose.Cells Cells.CopyRow method | C# copy worksheet rows Aspose | Excel row transfer using Aspose.Cells | duplicate rows in Xlsx with Aspose | worksheet row copy operation .NET

using System;
using Aspose.Cells;

namespace RowCopyDemo
{
    // The example creates a workbook, fills a source worksheet with header and data rows, adds a destination worksheet, and uses Cells.CopyRow to copy each row from the source to the destination before saving the file as RowCopyDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize a new workbook
                Workbook workbook = new Workbook();

                // Access the first worksheet as the source sheet and rename it
                Worksheet sourceSheet = workbook.Worksheets[0];
                sourceSheet.Name = "Source";

                // Add a second worksheet as the destination sheet
                Worksheet destinationSheet = workbook.Worksheets.Add("Destination");

                // Populate the source worksheet with sample data
                // Header row (row index 0)
                sourceSheet.Cells["A1"].PutValue("Name");
                sourceSheet.Cells["B1"].PutValue("Age");
                sourceSheet.Cells["C1"].PutValue("Country");

                // Data rows
                sourceSheet.Cells["A2"].PutValue("Alice");
                sourceSheet.Cells["B2"].PutValue(28);
                sourceSheet.Cells["C2"].PutValue("USA");

                sourceSheet.Cells["A3"].PutValue("Bob");
                sourceSheet.Cells["B3"].PutValue(35);
                sourceSheet.Cells["C3"].PutValue("Canada");

                // ------------------------------------------------------------
                // Transfer rows from source to destination using Cells.CopyRow
                // ------------------------------------------------------------

                // Copy header row (row 0) from source to destination row 0
                destinationSheet.Cells.CopyRow(sourceSheet.Cells, 0, 0);

                // Copy first data row (row 1) to destination row 1
                destinationSheet.Cells.CopyRow(sourceSheet.Cells, 1, 1);

                // Copy second data row (row 2) to destination row 2
                destinationSheet.Cells.CopyRow(sourceSheet.Cells, 2, 2);

                // Optionally, you can copy additional rows by adjusting the indices
                // Example: destinationSheet.Cells.CopyRow(sourceSheet.Cells, sourceRowIndex, destinationRowIndex);

                // Save the workbook to verify the result
                string outputPath = "RowCopyDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Row transfer completed successfully. Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred during the row transfer operation:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
