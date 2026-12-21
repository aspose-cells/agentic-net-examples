// Title: How to retrieve a formatted date string from an Excel cell using GetStringValue with the DisplayString strategy in Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# get cell value as displayed string with date format | GetStringValue DisplayString example for formatted Excel date in .NET | Read formatted cell value using CellValueFormatStrategy in Aspose.Cells | C# retrieve Excel cell's formatted string using GetStringValue | Aspose.Cells GetStringValue with DisplayString to obtain mm-dd-yyyy output
// Tags: GetStringValue DisplayString Aspose.Cells | read formatted Excel cell C# | CellValueFormatStrategy DisplayString usage | extract formatted date from workbook Aspose.Cells | apply number format and retrieve string Aspose.Cells

using System;
using Aspose.Cells;

namespace AsposeCellsGetStringValueDemo
{
    // The example creates a workbook, writes the current date into cell B2, applies a built‑in date format (mm‑dd‑yyyy), and then uses Cell.GetStringValue with CellValueFormatStrategy.DisplayString to obtain the value exactly as Excel displays it, demonstrating raw and other strategy outputs before disposing the workbook.
    class Program
    {
        static void Main(string[] args)
        {
            // Path for the temporary workbook
            const string workbookPath = "SampleWorkbook.xlsx";

            // ------------------------------------------------------------
            // 1. Create a workbook and apply a number format to a cell.
            // ------------------------------------------------------------
            Workbook workbook = new Workbook();
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Put a date value into cell B2
            Cell dateCell = cells["B2"];
            dateCell.PutValue(DateTime.Now);

            // Apply a date format (e.g., "mm-dd-yyyy")
            Style style = workbook.CreateStyle();
            style.Number = 14; // Built‑in date format
            dateCell.SetStyle(style);

            // Save the workbook (optional, just to visualize the result)
            workbook.Save(workbookPath, SaveFormat.Xlsx);

            // ------------------------------------------------------------
            // 2. Retrieve the cell's formatted string value using GetStringValue
            //    with the formatting strategy.
            // ------------------------------------------------------------
            // The enum CellValueFormatStrategy defines how the value is returned.
            // DisplayString returns the value exactly as Excel would display it,
            // taking the cell's style and column width into account.
            string formattedValue = dateCell.GetStringValue(CellValueFormatStrategy.DisplayString);

            Console.WriteLine("Formatted string value (DisplayString strategy): " + formattedValue);

            // ------------------------------------------------------------
            // 3. Demonstrate other strategies for comparison (optional)
            // ------------------------------------------------------------
            string rawValue = dateCell.GetStringValue(CellValueFormatStrategy.None);
            string cellStyleValue = dateCell.GetStringValue(CellValueFormatStrategy.CellStyle);
            string displayStyleValue = dateCell.GetStringValue(CellValueFormatStrategy.DisplayStyle);

            Console.WriteLine("Raw value (None): " + rawValue);
            Console.WriteLine("CellStyle value: " + cellStyleValue);
            Console.WriteLine("DisplayStyle value: " + displayStyleValue);

            // Clean up
            workbook.Dispose();
        }
    }
}
