// Title: Disable the PivotTable wizard ribbon in an Excel workbook using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# hide PivotTable wizard ribbon before saving workbook | programmatically turn off PivotTable UI ribbon in generated Excel file with Aspose.Cells | set EnableWizard false for all PivotTables using Aspose.Cells .NET | remove PivotTable ribbon items from Excel workbook via Aspose.Cells API | disable PivotTable wizard UI in .NET Excel export
// Tags: Aspose.Cells PivotTable EnableWizard | remove PivotTable wizard ribbon .NET | programmatic Excel UI customization Aspose.Cells | C# iterate workbook worksheets PivotTables | save workbook without PivotTable UI elements

using System;
using Aspose.Cells;
using Aspose.Cells.Pivot;

namespace DisablePivotTableRibbons
{
    // The example loads an existing or new workbook, loops through each worksheet and its PivotTable collection, sets the EnableWizard property of every PivotTable to false to suppress the PivotTable wizard ribbon, and then saves the workbook as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths to the input and output workbooks.
            // Adjust these paths as needed for your environment.
            string inputFile = "input.xlsx";
            string outputFile = "output.xlsx";

            try
            {
                // Load the workbook. If the file does not exist, a new workbook will be created.
                Workbook workbook = File.Exists(inputFile) ? new Workbook(inputFile) : new Workbook();

                // Iterate through all worksheets in the workbook.
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    // Each worksheet may contain zero or more PivotTables.
                    PivotTableCollection pivotTables = sheet.PivotTables;

                    // Disable the PivotTable wizard (ribbon) for each PivotTable.
                    for (int i = 0; i < pivotTables.Count; i++)
                    {
                        PivotTable pivot = pivotTables[i];
                        // The EnableWizard property controls whether the PivotTable wizard UI is available.
                        // Setting it to false removes the related ribbon items when the workbook is opened in Excel.
                        pivot.EnableWizard = false;
                    }
                }

                // Save the modified workbook.
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved successfully to '{outputFile}'.");
            }
            catch (Exception ex)
            {
                // Report any errors that occur during processing.
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
