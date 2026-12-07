// Title: Load an existing Excel workbook, add a formula that references a cell in another workbook, and save the file using Aspose.Cells for .NET (C#)
// Common Searches: how to add an external workbook reference formula in Aspose.Cells C# | Aspose.Cells calculate formula that links to another Excel file and save result | C# load Excel file and set formula ='[OtherFile.xlsx]Sheet1'!A1 using Aspose.Cells | set Workbook.FileName property for external references with Aspose.Cells .NET | save workbook after updating external cell reference in Aspose.Cells
// Tags: Aspose.Cells external workbook formula | Workbook.FileName property for external links | calculate formulas with external references Aspose.Cells | save workbook after modifying formula C# | load workbook assign external cell reference Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace ExternalFormulaDemo
{
    // The example demonstrates how to load an existing Excel workbook with Aspose.Cells, configure the Workbook.FileName property so external references are resolved, construct a formula that points to a specific cell in another workbook (e.g., ='[OtherFile.xlsx]Sheet1'!A1), assign the formula to a cell, trigger calculation to retrieve the external value, and finally save the updated workbook to a new file while handling missing files and runtime errors.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 3)
            {
                Console.WriteLine("Usage: ExternalFormulaDemo <inputWorkbook> <externalWorkbook> <outputWorkbook>");
                return;
            }

            string inputWorkbookPath = args[0];
            string externalWorkbookPath = args[1];
            string outputWorkbookPath = args[2];

            // Verify that the input files exist
            if (!File.Exists(inputWorkbookPath))
            {
                Console.WriteLine($"Error: Input workbook not found at '{inputWorkbookPath}'.");
                return;
            }

            if (!File.Exists(externalWorkbookPath))
            {
                Console.WriteLine($"Error: External workbook not found at '{externalWorkbookPath}'.");
                return;
            }

            try
            {
                // Load the existing workbook
                Workbook workbook = new Workbook(inputWorkbookPath);

                // IMPORTANT: Set the FileName property so Aspose.Cells can resolve external references correctly
                workbook.FileName = Path.GetFullPath(inputWorkbookPath);

                // Get the first worksheet (you can change the index or name as needed)
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // Build the external reference formula.
                // Aspose.Cells expects the external file name (without path) inside square brackets.
                // Example: ='[ExternalFile.xlsx]Sheet1'!A1
                string externalFileName = Path.GetFileName(externalWorkbookPath);
                string externalSheetName = "Sheet1"; // adjust if the sheet name differs
                string externalCellAddress = "A1";   // adjust if you need a different cell

                string formula = $"='[{externalFileName}]{externalSheetName}'!{externalCellAddress}";

                // Place the formula in a cell (e.g., B1)
                cells["B1"].Formula = formula;

                Console.WriteLine($"Set formula in B1: {formula}");

                // Calculate formulas so the external value is fetched (if the external file is accessible)
                workbook.CalculateFormula();

                // Save the modified workbook
                workbook.Save(outputWorkbookPath);
                Console.WriteLine($"Workbook saved successfully to '{outputWorkbookPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbooks:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
