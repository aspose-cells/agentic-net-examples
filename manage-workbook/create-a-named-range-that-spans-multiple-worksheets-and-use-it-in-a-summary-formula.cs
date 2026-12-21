// Title: Create a multi‑sheet named range and calculate its total with a SUM formula using Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# define a named range that includes cells from multiple worksheets | C# Aspose.Cells sum values across sheets using a named range | How to add a multi‑sheet named range in Aspose.Cells and reference it in a formula | Aspose.Cells .NET example of GetRanges for a named range spanning several sheets | Calculate total of ranges on Sheet1 and Sheet2 with Aspose.Cells formula
// Tags: multi-sheet named range Aspose.Cells C# | SUM formula referencing named range Aspose.Cells | create named range across worksheets Aspose.Cells | GetRanges method for multi-area name Aspose.Cells | calculate workbook formulas Aspose.Cells .NET | save workbook as XLSX Aspose.Cells

using System;
using Aspose.Cells;

namespace NamedRangeMultiSheetDemo
{
    // The example creates a new Workbook, adds a second worksheet named "Sheet2", populates A1:A3 on both sheets, defines a named range "MultiSheetRange" that references those cells across Sheet1 and Sheet2, displays the individual referenced areas, inserts a SUM formula that uses the named range into Sheet1!B1, calculates all formulas, outputs the computed sum, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook (default sheet is Sheet1)
            Workbook workbook = new Workbook();

            // Add a second worksheet named "Sheet2"
            int sheet2Index = workbook.Worksheets.Add();
            Worksheet sheet2 = workbook.Worksheets[sheet2Index];
            sheet2.Name = "Sheet2";

            // Populate data in Sheet1 (A1:A3)
            Worksheet sheet1 = workbook.Worksheets[0];
            sheet1.Name = "Sheet1";
            sheet1.Cells["A1"].PutValue(10);
            sheet1.Cells["A2"].PutValue(20);
            sheet1.Cells["A3"].PutValue(30);

            // Populate data in Sheet2 (A1:A3)
            sheet2.Cells["A1"].PutValue(5);
            sheet2.Cells["A2"].PutValue(15);
            sheet2.Cells["A3"].PutValue(25);

            // Create a named range that spans both worksheets
            // The RefersTo string uses a comma to separate the two areas
            int nameIndex = workbook.Worksheets.Names.Add("MultiSheetRange");
            Name multiSheetName = workbook.Worksheets.Names[nameIndex];
            multiSheetName.RefersTo = "=Sheet1!$A$1:$A$3,Sheet2!$A$1:$A$3";

            // Optional: display the individual ranges that the name refers to
            Aspose.Cells.Range[] referredRanges = multiSheetName.GetRanges();
            Console.WriteLine("Named range \"MultiSheetRange\" refers to the following areas:");
            foreach (var r in referredRanges)
            {
                Console.WriteLine($" - {r.RefersTo}");
            }

            // Use the named range in a summary formula (SUM across both sheets)
            // Place the formula in Sheet1 cell B1
            sheet1.Cells["B1"].Formula = "=SUM(MultiSheetRange)";

            // Calculate all formulas in the workbook
            workbook.CalculateFormula();

            // Retrieve and display the result
            Console.WriteLine($"Sum of values in MultiSheetRange: {sheet1.Cells["B1"].Value}");

            // Save the workbook to verify the result in Excel
            string outputPath = "MultiSheetNamedRangeDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\"");
        }
    }
}
