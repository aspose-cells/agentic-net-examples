// Title: How to define a workbook‑level named range that points to a hidden worksheet range in Aspose.Cells for .NET (C#)
// Common Searches: Aspose.Cells C# create hidden worksheet and use it in a named range for calculations | Define a global named range referencing a hidden sheet with Aspose.Cells .NET | Add a hidden sheet and set the RefersTo property of a name in Aspose.Cells | Sum values from a hidden worksheet using a named range in Aspose.Cells C# | Programmatically hide a worksheet and reference its cells via a name in Aspose.Cells
// Tags: add hidden sheet programmatically Aspose.Cells | set RefersTo property for workbook name Aspose.Cells | use named range for internal calculations C# | apply SUM formula to named range Aspose.Cells | save workbook as XLSX using Aspose.Cells

using System;
using Aspose.Cells;

namespace NamedRangeHiddenWorksheetDemo
{
    // The example creates a new workbook, adds a hidden worksheet named "HiddenData" with sample values, defines a global named range "CalcRange" that refers to the hidden range, uses a SUM formula on a visible sheet referencing that name, calculates the result, outputs it, and saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (default format is XLSX)
                Workbook workbook = new Workbook();

                // ------------------------------------------------------------
                // 1. Create a hidden worksheet that will hold internal data
                // ------------------------------------------------------------
                int hiddenSheetIndex = workbook.Worksheets.Add();
                Worksheet hiddenSheet = workbook.Worksheets[hiddenSheetIndex];
                hiddenSheet.Name = "HiddenData";
                hiddenSheet.IsVisible = false; // hide from UI

                // Populate sample data in the hidden sheet (range A1:B2)
                Cells hiddenCells = hiddenSheet.Cells;
                hiddenCells["A1"].PutValue(10);
                hiddenCells["A2"].PutValue(20);
                hiddenCells["B1"].PutValue(30);
                hiddenCells["B2"].PutValue(40);

                // ------------------------------------------------------------
                // 2. Define a named range that points to the hidden range
                // ------------------------------------------------------------
                // Global (workbook‑level) named range referring to HiddenData!A1:B2
                string namedRangeRef = "'HiddenData'!A1:B2";

                // Add the name to the workbook's name collection (global scope)
                // The Add method that accepts only the name returns the index;
                // then set the RefersTo property.
                int nameIndex = workbook.Worksheets.Names.Add("CalcRange");
                Name calcRange = workbook.Worksheets.Names[nameIndex];
                calcRange.RefersTo = namedRangeRef;

                // ------------------------------------------------------------
                // 3. Use the named range in a formula on a visible sheet
                // ------------------------------------------------------------
                Worksheet visibleSheet = workbook.Worksheets[0]; // default first sheet
                Cells visibleCells = visibleSheet.Cells;
                visibleCells["C1"].Formula = "=SUM(CalcRange)";

                // Calculate all formulas in the workbook
                workbook.CalculateFormula();

                // Display the calculated result
                Console.WriteLine("Result of SUM(CalcRange) on visible sheet: " + visibleCells["C1"].StringValue);

                // ------------------------------------------------------------
                // 4. Save the workbook to verify the named range and hidden sheet
                // ------------------------------------------------------------
                string outputPath = "NamedRangeHiddenWorksheetDemo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                // Output any unexpected errors
                Console.WriteLine("An error occurred: " + ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
