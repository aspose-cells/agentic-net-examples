// Title: Switch an Aspose.Cells workbook to the 1904 date system in C# (.NET)
// Common Searches: Aspose.Cells C# enable 1904 date system for a workbook | How to set Workbook.Settings.Date1904 to true in .NET | Change Excel serial date base to 1904 using Aspose.Cells API | Disable the default 1900 date system in Aspose.Cells | Example of using 1904 date system with Aspose.Cells C#
// Tags: Aspose.Cells Settings.Date1904 property | C# switch Excel date system to 1904 | Aspose.Cells disable default 1900 date system | Excel serial date handling with Aspose.Cells | Workbook date system configuration Aspose.Cells

using System;
using Aspose.Cells;

// The example creates a new Workbook, activates the 1904 date system by setting Workbook.Settings.Date1904 to true, writes a sample date to cell A1, saves the file as DateSystemDemo.xlsx, and prints the cell's numeric serial value, demonstrating how to disable the default 1900 date system in Aspose.Cells for .NET.
class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (empty)
            Workbook workbook = new Workbook();

            // Use the 1904 date system instead of the default 1900 system.
            workbook.Settings.Date1904 = true;

            // Demonstrate the effect by inserting a known date.
            Worksheet sheet = workbook.Worksheets[0];
            DateTime sampleDate = new DateTime(1900, 1, 1);
            sheet.Cells["A1"].PutValue(sampleDate);

            // Save the workbook to disk.
            string outputPath = "DateSystemDemo.xlsx";
            workbook.Save(outputPath, SaveFormat.Xlsx);
            Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");

            // Output the underlying numeric value of the date cell.
            Console.WriteLine($"Cell A1 numeric value (serial): {sheet.Cells["A1"].DoubleValue}");
        }
        catch (Exception ex)
        {
            // Report any errors that occur during processing.
            Console.WriteLine("An error occurred:");
            Console.WriteLine(ex.ToString());
        }
    }
}
