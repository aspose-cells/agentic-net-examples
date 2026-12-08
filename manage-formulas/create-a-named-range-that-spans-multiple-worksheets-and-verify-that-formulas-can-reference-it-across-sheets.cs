// Title: Define a workbook‑level named range that spans multiple worksheets and use it in a SUM formula with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create a named range that includes cells from two different worksheets | How to sum values from a multi‑sheet named range using Aspose.Cells in .NET | Retrieve and verify areas of a workbook‑level named range with Aspose.Cells C# | Set formula to reference a named range covering Sheet1 and Sheet2 in Aspose.Cells | Calculate SUM of a multi‑area named range across worksheets with Aspose.Cells
// Tags: Aspose.Cells workbook-level named range across worksheets | C# Aspose.Cells multi‑area range RefersTo syntax | SUM formula referencing multi-sheet named range Aspose.Cells | GetRanges method Aspose.Cells C# | Create and calculate named range formulas Aspose.Cells

using System;
using Aspose.Cells;

namespace NamedRangeMultiSheetDemo
{
    // The example creates a workbook with two sheets, fills Sheet1!A1:A3 and Sheet2!B1:B3, defines a workbook‑level named range that spans both areas, prints the referenced ranges, assigns a SUM formula that uses the named range to Sheet1!C1, calculates the workbook, outputs the result, and saves the file as MultiSheetNamedRangeDemo.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (default contains one worksheet)
                Workbook workbook = new Workbook();

                // Ensure we have at least two worksheets
                Worksheet sheet1 = workbook.Worksheets[0];
                sheet1.Name = "Sheet1";

                int sheet2Index = workbook.Worksheets.Add();
                Worksheet sheet2 = workbook.Worksheets[sheet2Index];
                sheet2.Name = "Sheet2";

                // Populate data in Sheet1 (A1:A3)
                sheet1.Cells["A1"].PutValue(1);
                sheet1.Cells["A2"].PutValue(2);
                sheet1.Cells["A3"].PutValue(3);

                // Populate data in Sheet2 (B1:B3)
                sheet2.Cells["B1"].PutValue(4);
                sheet2.Cells["B2"].PutValue(5);
                sheet2.Cells["B3"].PutValue(6);

                // Create a workbook‑level named range that spans both sheets
                // The RefersTo string must start with '=' and list each area separated by commas
                int nameIndex = workbook.Worksheets.Names.Add("MultiSheetRange");
                Name multiRangeName = workbook.Worksheets.Names[nameIndex];
                multiRangeName.RefersTo = "=Sheet1!$A$1:$A$3,Sheet2!$B$1:$B$3";

                // Verify the named range refers to the expected areas
                Console.WriteLine("Named range 'MultiSheetRange' refers to: " + multiRangeName.RefersTo);
                Aspose.Cells.Range[] referredRanges = multiRangeName.GetRanges();
                for (int i = 0; i < referredRanges.Length; i++)
                {
                    Console.WriteLine($"  Area {i + 1}: {referredRanges[i].RefersTo}");
                }

                // Use the named range in a formula on Sheet1 cell C1
                sheet1.Cells["C1"].Formula = "=SUM(MultiSheetRange)";

                // Calculate all formulas in the workbook
                workbook.CalculateFormula();

                // Retrieve and display the result of the formula
                object result = sheet1.Cells["C1"].Value;
                Console.WriteLine($"Result of SUM(MultiSheetRange) in Sheet1!C1: {result}");

                // Save the workbook to verify manually if needed
                string outputPath = "MultiSheetNamedRangeDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
