// Title: How to reference a workbook‑scoped named range in a SUM formula with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create workbook scoped named range and use it in a formula | C# sum values of a named range using Aspose.Cells | Add a workbook‑level named range to an Excel file with Aspose.Cells .NET | Calculate SUM of a named range programmatically in Aspose.Cells | Reference a named range in cell B1 formula with Aspose.Cells example | Set RefersTo for a workbook scoped name in Aspose.Cells C#
// Tags: workbook scoped named range creation Aspose.Cells | SUM formula using named range Aspose.Cells | RefersTo property assignment Aspose.Cells | formula calculation workbook Aspose.Cells | export workbook to XLSX Aspose.Cells

using System;
using Aspose.Cells;

// The example creates a new workbook, defines a workbook‑scoped named range "MyRange" that points to Data!A1:A3, inserts the formula =SUM(MyRange) into cell B1, forces formula calculation, reads the resulting sum, and saves the file as WorkbookNamedRangeSum.xlsx using Aspose.Cells for .NET.
class Program
{
    static void Main()
    {
        try
        {
            // ------------------------------------------------------------
            // 1. Create a new workbook and get the first worksheet.
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet worksheet = workbook.Worksheets[0];
            worksheet.Name = "Data";

            // ------------------------------------------------------------
            // 2. Populate cells A1:A3 with numeric values.
            // ------------------------------------------------------------
            worksheet.Cells["A1"].PutValue(10);
            worksheet.Cells["A2"].PutValue(20);
            worksheet.Cells["A3"].PutValue(30);

            // ------------------------------------------------------------
            // 3. Define a **workbook‑scoped** named range called "MyRange"
            //    that refers to the cells we just filled.
            // ------------------------------------------------------------
            // Adding a name to the workbook's Names collection creates a
            // workbook‑scoped name (as opposed to a worksheet‑scoped name).
            int nameIndex = workbook.Worksheets.Names.Add("MyRange");
            Name myRangeName = workbook.Worksheets.Names[nameIndex];

            // The RefersTo string must start with '=' and include the sheet name.
            myRangeName.RefersTo = $"=Data!$A$1:$A$3";

            // Optional: display the RefersTo string for verification.
            Console.WriteLine($"Named range \"MyRange\" refers to: {myRangeName.RefersTo}");

            // ------------------------------------------------------------
            // 4. Use the named range in a formula.
            // ------------------------------------------------------------
            // Place the formula in cell B1.
            worksheet.Cells["B1"].Formula = "=SUM(MyRange)";

            // ------------------------------------------------------------
            // 5. Calculate all formulas in the workbook.
            // ------------------------------------------------------------
            workbook.CalculateFormula();

            // ------------------------------------------------------------
            // 6. Retrieve and display the result of the SUM formula.
            // ------------------------------------------------------------
            object sumResult = worksheet.Cells["B1"].Value;
            Console.WriteLine($"Result of SUM(MyRange): {sumResult}");

            // ------------------------------------------------------------
            // 7. Save the workbook to disk.
            // ------------------------------------------------------------
            string outputPath = "WorkbookNamedRangeSum.xlsx";
            workbook.Save(outputPath);
            Console.WriteLine($"Workbook saved to \"{outputPath}\"");
        }
        catch (Exception ex)
        {
            // Any unexpected error will be printed to the console.
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.Message);
        }
    }
}
