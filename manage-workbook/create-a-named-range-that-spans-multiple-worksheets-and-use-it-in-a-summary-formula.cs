// Title: How to define a named range that spans multiple worksheets and use it in a SUM formula with Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create named range covering Sheet1 and Sheet2 | C# sum values from multiple sheets using a named range in Aspose.Cells | Define multi-worksheet named range and reference it in a formula with Aspose.Cells | Calculate workbook formulas after adding a cross-sheet named range in .NET | Save Excel file with multi-sheet named range using Aspose.Cells C#
// Tags: create multi-sheet named range Aspose.Cells C# | sum across worksheets using named range Aspose.Cells | define cross-sheet named range .NET | calculate workbook formulas Aspose.Cells | save workbook as xlsx Aspose.Cells

using System;
using Aspose.Cells;

namespace MultiSheetNamedRangeDemo
{
    // The example creates a new Workbook, adds a second worksheet and a Summary sheet, populates A1:A3 on both Sheet1 and Sheet2, defines a named range (MyMultiSheetRange) that references the two sheets, inserts a SUM formula on the Summary sheet that uses this named range, calculates all formulas, outputs the summed result, and saves the workbook as MultiSheetNamedRange.xlsx.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (default sheet is Sheet1)
                Workbook workbook = new Workbook();

                // Add two more worksheets: Sheet2 and Summary
                int sheet2Index = workbook.Worksheets.Add();
                Worksheet sheet2 = workbook.Worksheets[sheet2Index];
                sheet2.Name = "Sheet2";

                int summaryIndex = workbook.Worksheets.Add();
                Worksheet summarySheet = workbook.Worksheets[summaryIndex];
                summarySheet.Name = "Summary";

                // Populate data in Sheet1 (A1:A3)
                Worksheet sheet1 = workbook.Worksheets[0]; // default Sheet1
                sheet1.Cells["A1"].PutValue(10);
                sheet1.Cells["A2"].PutValue(20);
                sheet1.Cells["A3"].PutValue(30);

                // Populate data in Sheet2 (A1:A3)
                sheet2.Cells["A1"].PutValue(5);
                sheet2.Cells["A2"].PutValue(15);
                sheet2.Cells["A3"].PutValue(25);

                // Create a named range that spans both worksheets
                // The RefersTo string must start with '=' and list each area separated by commas
                int nameIndex = workbook.Worksheets.Names.Add("MyMultiSheetRange");
                Name multiSheetRange = workbook.Worksheets.Names[nameIndex];
                multiSheetRange.RefersTo = "=Sheet1!$A$1:$A$3,Sheet2!$A$1:$A$3";

                // Use the named range in a summary formula on the Summary sheet
                summarySheet.Cells["A1"].Formula = "=SUM(MyMultiSheetRange)";

                // Calculate all formulas in the workbook
                workbook.CalculateFormula();

                // Retrieve and display the result
                object sumResult = summarySheet.Cells["A1"].Value;
                Console.WriteLine("Sum of values in MyMultiSheetRange: " + sumResult);

                // Save the workbook to a file
                string outputPath = "MultiSheetNamedRange.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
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
