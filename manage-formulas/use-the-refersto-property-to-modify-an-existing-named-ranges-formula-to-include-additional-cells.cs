// Title: How to expand an existing named range by updating its RefersTo property in Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells add a cell to an existing named range using RefersTo | extend a named range with union operator in Aspose.Cells .NET | modify RefersTo string to include additional cells in Aspose.Cells workbook | update named range MyRange to include A4 in Aspose.Cells C# example | Aspose.Cells calculate formula after changing named range reference
// Tags: aspocells modify named range reference | c# named range union operator | update RefersTo property aspocells | expand named range to include additional cells | calculate workbook after named range change c#

using System;
using Aspose.Cells;

namespace RefersToModificationDemo
{
    // The example creates a workbook, defines a named range "MyRange" that initially points to A1:A3, then expands its RefersTo property by appending cell A4 using the union (comma) operator, applies a SUM formula that references the updated range, recalculates the workbook, and saves the file as an XLSX document.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -----------------------------------------------------------------
                // 1. Create a new workbook and get the first worksheet.
                // -----------------------------------------------------------------
                Workbook workbook = new Workbook();
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "Sheet1";

                // -----------------------------------------------------------------
                // 2. Populate some data that will be part of the named range.
                // -----------------------------------------------------------------
                sheet.Cells["A1"].PutValue(10);
                sheet.Cells["A2"].PutValue(20);
                sheet.Cells["A3"].PutValue(30);
                sheet.Cells["A4"].PutValue(40); // This cell will be added later.

                // -----------------------------------------------------------------
                // 3. Create a named range that initially refers to A1:A3.
                // -----------------------------------------------------------------
                int nameIndex = workbook.Worksheets.Names.Add("MyRange");
                Name myRange = workbook.Worksheets.Names[nameIndex];
                // The RefersTo string must start with an equal sign.
                myRange.RefersTo = "=Sheet1!$A$1:$A$3";

                Console.WriteLine("Original RefersTo: " + myRange.RefersTo);

                // -----------------------------------------------------------------
                // 4. Modify the RefersTo property to include an additional cell (A4).
                //    We simply append the new address using the union operator (comma).
                // -----------------------------------------------------------------
                string currentRefersTo = myRange.RefersTo; // e.g., "=Sheet1!$A$1:$A$3"
                // Append the new cell reference.
                string updatedRefersTo = currentRefersTo + ",Sheet1!$A$4";
                myRange.RefersTo = updatedRefersTo;

                Console.WriteLine("Updated RefersTo: " + myRange.RefersTo);

                // -----------------------------------------------------------------
                // 5. Use the named range in a formula and recalculate.
                // -----------------------------------------------------------------
                sheet.Cells["B1"].Formula = "=SUM(MyRange)";
                workbook.CalculateFormula();

                Console.WriteLine("Sum of MyRange after modification: " + sheet.Cells["B1"].Value);

                // -----------------------------------------------------------------
                // 6. Save the workbook to verify the changes visually (optional).
                // -----------------------------------------------------------------
                string outputPath = "RefersToModificationDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine("Workbook saved to: " + outputPath);
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred: " + ex.Message);
            }
        }
    }
}
