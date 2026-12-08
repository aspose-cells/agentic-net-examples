// Title: Enable the 1904 date system in Aspose.Cells for .NET and evaluate date formulas with C#
// Common Searches: C# Aspose.Cells set workbook to use 1904 date system for legacy Mac Excel files | How to calculate dates with the 1904 date system in Aspose.Cells .NET | Aspose.Cells workbook.Settings.Date1904 true example code | Add days to a date cell using Aspose.Cells with the 1904 date system | Force formula calculation after enabling 1904 date system in Aspose.Cells
// Tags: Aspose.Cells 1904 date system activation | C# workbook.Settings.Date1904 property | date formula calculation with legacy 1904 system | custom number format mm/dd/yyyy in Aspose.Cells | calculate formulas and save workbook Aspose.Cells

using System;
using Aspose.Cells;

// The example creates a new Workbook, activates the 1904 date system via workbook.Settings.Date1904, inserts a sample date with a custom "mm/dd/yyyy" format, adds a formula that adds 30 days, forces formula calculation, prints the original and calculated values, and saves the workbook as an XLSX file.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (empty)
            Workbook workbook = new Workbook();

            // ------------------------------------------------------------
            // Set the calculation engine to use the 1904 date system.
            // This is required for legacy spreadsheets that were created
            // with the 1904 date system (e.g., older Mac Excel files).
            // ------------------------------------------------------------
            workbook.Settings.Date1904 = true;

            // Access the first worksheet and its cells collection
            Worksheet worksheet = workbook.Worksheets[0];
            Cells cells = worksheet.Cells;

            // -----------------------------------------------------------------
            // Demonstrate how dates are interpreted under the 1904 system.
            // Insert a known date (January 1, 2000) into cell A1.
            // Apply a custom number format so the date is displayed as text.
            // -----------------------------------------------------------------
            DateTime sampleDate = new DateTime(2000, 1, 1);
            cells["A1"].PutValue(sampleDate);

            Style dateStyle = workbook.CreateStyle();
            dateStyle.Custom = "mm/dd/yyyy";
            cells["A1"].SetStyle(dateStyle);

            // -----------------------------------------------------------------
            // Add a simple date-dependent formula: add 30 days to the date in A1.
            // The formula will be evaluated using the 1904 date system.
            // -----------------------------------------------------------------
            cells["B1"].Formula = "=A1+30";

            // Force calculation of all formulas
            workbook.CalculateFormula();

            // Output the results to the console
            Console.WriteLine("Cell A1 (original date)   : " + cells["A1"].StringValue);
            Console.WriteLine("Cell B1 (formula)         : " + cells["B1"].Formula);
            Console.WriteLine("Cell B1 (calculated value): " + cells["B1"].StringValue);

            // Save the workbook so you can inspect it manually if needed
            string outputPath = "1904DateSystemDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to \"{outputPath}\"");
        }
        catch (Exception ex)
        {
            // Any exception (e.g., missing license, I/O errors) will be reported here.
            Console.Error.WriteLine("An error occurred: " + ex.Message);
            Console.Error.WriteLine(ex.StackTrace);
        }
    }
}
