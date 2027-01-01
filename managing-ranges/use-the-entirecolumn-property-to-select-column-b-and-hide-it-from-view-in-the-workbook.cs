// Title: Hide column B in an Excel workbook using Aspose.Cells EntireColumn property in C#
// Common Searches: C# Aspose.Cells hide a specific column using EntireColumn | How to hide column B in an XLSX file with Aspose.Cells for .NET | Using Aspose.Cells Range.EntireColumn to hide worksheet columns in C# | Programmatically hide Excel columns with Aspose.Cells HideColumn method | Aspose.Cells hide column example C# workbook
// Tags: Aspose.Cells Range.EntireColumn property | C# Worksheet.Cells.HideColumn API | Excel column visibility manipulation Aspose.Cells | Saving workbook after column hide Aspose.Cells | Hide specific worksheet column .NET Aspose.Cells

using System;
using Aspose.Cells;

namespace HideColumnExample
{
    // The example creates a workbook, adds sample data, builds a one‑cell range at B1, retrieves the full column via the EntireColumn property, hides column B with Worksheet.Cells.HideColumn, and saves the file as HideColumnB.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (default format is XLSX)
                Workbook workbook = new Workbook();

                // Access the first worksheet
                Worksheet worksheet = workbook.Worksheets[0];

                // OPTIONAL: Add some data so you can see the effect
                worksheet.Cells["A1"].PutValue("Item");
                worksheet.Cells["B1"].PutValue("Price");
                worksheet.Cells["A2"].PutValue("Apple");
                worksheet.Cells["B2"].PutValue(2.5);
                worksheet.Cells["A3"].PutValue("Orange");
                worksheet.Cells["B3"].PutValue(1.8);

                // Create a range that starts at cell B1 (row 0, column 1)
                // The range size is 1 row x 1 column – we only need a single cell to obtain the column.
                Aspose.Cells.Range rangeInColumnB = worksheet.Cells.CreateRange(0, 1, 1, 1);

                // Use the EntireColumn property to get a Range representing the whole column B
                Aspose.Cells.Range entireColumnB = rangeInColumnB.EntireColumn;

                // Determine the column index of the entire column (should be 1 for column B)
                int columnIndex = entireColumnB.FirstColumn;

                // Hide the column using the worksheet's Cells collection
                worksheet.Cells.HideColumn(columnIndex);

                // Save the workbook to verify the column is hidden
                string outputPath = "HideColumnB.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Workbook saved to '{outputPath}'. Column B has been hidden.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
