// Title: How to set a named range RefersTo to an absolute address in Aspose.Cells for .NET so it stays fixed after inserting rows or columns
// Common Searches: Aspose.Cells C# set named range RefersTo with absolute $A$1:$A$3 address | prevent named range from moving when inserting rows using Aspose.Cells | C# Aspose.Cells example of absolute reference in a named range | keep named range fixed after adding columns in Aspose.Cells | Aspose.Cells named range RefersTo formula syntax C#
// Tags: Aspose.Cells named range absolute address | C# set RefersTo property Aspose.Cells | named range stability after row insertion Aspose.Cells | Aspose.Cells workbook named range formula usage | absolute cell reference in Aspose.Cells named range

using System;
using Aspose.Cells;

namespace AsposeCellsNamedRangeDemo
{
    // The example creates a workbook, fills cells A1:A3, adds a named range "MyRange" with RefersTo set to the absolute address "=Sheet1!$A$1:$A$3", inserts a row and a column to show the RefersTo string remains unchanged, uses the named range in a SUM formula, calculates the result, and saves the file as NamedRangeAbsoluteDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook and get the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];
                worksheet.Name = "Sheet1";

                // Populate some data in column A (A1:A3)
                worksheet.Cells["A1"].PutValue(10);
                worksheet.Cells["A2"].PutValue(20);
                worksheet.Cells["A3"].PutValue(30);

                // Add a named range called "MyRange"
                int nameIndex = workbook.Worksheets.Names.Add("MyRange");
                Name namedRange = workbook.Worksheets.Names[nameIndex];

                // Set the RefersTo property using an absolute address.
                // The leading "=" is required for a formula-like reference.
                namedRange.RefersTo = "=Sheet1!$A$1:$A$3";

                // Display the RefersTo value before any modifications
                Console.WriteLine("RefersTo before any insertions: " + namedRange.RefersTo);

                // Insert a row above the first row (row index 0)
                worksheet.Cells.InsertRows(0, 1);
                Console.WriteLine("RefersTo after inserting a row: " + namedRange.RefersTo);

                // Insert a column to the left of the first column (column index 0)
                worksheet.Cells.InsertColumns(0, 1);
                Console.WriteLine("RefersTo after inserting a column: " + namedRange.RefersTo);

                // Use the named range in a formula to verify it still points to the original cells
                // After the insertions, the original data now resides in B2:B4
                worksheet.Cells["C1"].Formula = "=SUM(MyRange)";
                workbook.CalculateFormula();

                Console.WriteLine("Result of SUM(MyRange): " + worksheet.Cells["C1"].Value);

                // Save the workbook to verify the named range persists correctly
                string outputPath = "NamedRangeAbsoluteDemo.xlsx";
                workbook.Save(outputPath);
                Console.WriteLine("Workbook saved to: " + outputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
