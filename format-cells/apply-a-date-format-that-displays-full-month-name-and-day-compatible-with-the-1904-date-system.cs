// Title: Create an Excel workbook with the 1904 date system and apply a custom "mmmm d" date format using Aspose.Cells for .NET
// Common Searches: how to set a custom date format like "March 15" with Aspose.Cells in C# | Aspose.Cells example for using the 1904 date system and custom number format | C# code to apply "mmmm d" number format to a cell in an Excel workbook | formatting dates with full month name in a workbook that uses the 1904 date system | saving an Excel file with 1904 date system and custom date style using Aspose.Cells
// Tags: custom date format mmmm d Aspose.Cells | 1904 date system workbook Aspose.Cells | apply cell style custom number format .NET | format cell full month name Aspose.Cells | Excel 1904 date system C#

using System;
using Aspose.Cells;

// The example creates a new workbook, switches it to the 1904 date system, writes a DateTime value to cell A1, defines a style with the custom number format "mmmm d" to display the full month name and day, applies the style to the cell, prints the formatted string, and saves the workbook as DateFormat1904.xlsx.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (default is 1900 date system)
            Workbook workbook = new Workbook();

            // Switch to the 1904 date system
            workbook.Settings.Date1904 = true;

            // Access the first worksheet
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Put a sample date value (e.g., 15 March 2023)
            DateTime sampleDate = new DateTime(2023, 3, 15);
            Cell dateCell = cells["A1"];
            dateCell.PutValue(sampleDate);

            // Create a style with a custom number format that shows full month name and day
            // Excel format string: "mmmm d"
            Style dateStyle = workbook.CreateStyle();
            dateStyle.Custom = "mmmm d";

            // Apply the style to the cell
            dateCell.SetStyle(dateStyle);

            // Optional: display the formatted string in console
            Console.WriteLine("Formatted date string: " + dateCell.StringValue);

            // Save the workbook
            string outputPath = "DateFormat1904.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved to '{outputPath}'.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}
