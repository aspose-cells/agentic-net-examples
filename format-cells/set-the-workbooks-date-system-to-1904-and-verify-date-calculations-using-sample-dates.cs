// Title: Enable the 1904 date system and validate Excel serial dates with Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells set workbook to 1904 date system and read serial values | how to calculate day difference between two dates using 1904 date system in Aspose.Cells | retrieve Excel serial number for a specific date when workbook uses 1904 system | display negative serial dates as dates with Aspose.Cells C# example | convert 1904 Excel serial to DateTime using Aspose.Cells API
// Tags: Aspose.Cells set 1904 date system | Excel serial date calculation Aspose.Cells | C# date difference formula Aspose.Cells | negative serial date handling Aspose.Cells | custom date style application Aspose.Cells

using System;
using Aspose.Cells;

namespace Date1904Demo
{
    // This C# example creates a new Workbook, switches the workbook to the 1904 date system via workbook.Settings.Date1904, inserts two dates with a custom "mm/dd/yyyy" style, computes the day difference with a formula, extracts the internal Excel serial numbers, reconverts those serials back to DateTime using the 1904 base date, demonstrates handling of a negative serial value (date before 1904‑01‑01), and saves the result as an XLSX file.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new empty workbook
                Workbook workbook = new Workbook();

                // Set the workbook to use the 1904 date system
                workbook.Settings.Date1904 = true;
                Console.WriteLine("Workbook date system set to 1904: " + workbook.Settings.Date1904);

                // Access the first worksheet
                Worksheet sheet = workbook.Worksheets[0];
                Cells cells = sheet.Cells;

                // Create a date style (custom format)
                Style dateStyle = workbook.CreateStyle();
                dateStyle.Custom = "mm/dd/yyyy";

                // Sample dates
                DateTime date1 = new DateTime(2020, 1, 1);
                DateTime date2 = new DateTime(2020, 1, 15);

                // Put dates into cells and apply the date style
                Cell cellA1 = cells["A1"];
                cellA1.PutValue(date1);
                cellA1.SetStyle(dateStyle);

                Cell cellA2 = cells["A2"];
                cellA2.PutValue(date2);
                cellA2.SetStyle(dateStyle);

                // Formula to calculate the difference in days between the two dates
                Cell cellA3 = cells["A3"];
                cellA3.Formula = "=A2-A1"; // Result will be a number of days
                // Ensure the result is displayed as a number (no date format)
                Style numberStyle = workbook.CreateStyle();
                numberStyle.Number = 1; // General number format
                cellA3.SetStyle(numberStyle);

                // Calculate formulas
                workbook.CalculateFormula();

                // Retrieve serial numbers (internal Excel date values) and the difference
                double serialA1 = cellA1.DoubleValue;
                double serialA2 = cellA2.DoubleValue;
                double diffDays = cellA3.DoubleValue;

                Console.WriteLine();
                Console.WriteLine("=== Date System Verification (1904) ===");
                Console.WriteLine($"Cell A1 ({date1:MM/dd/yyyy}) serial value: {serialA1}");
                Console.WriteLine($"Cell A2 ({date2:MM/dd/yyyy}) serial value: {serialA2}");
                Console.WriteLine($"Difference (A2 - A1) in days: {diffDays}");

                // Verify that the serial numbers correspond to the 1904 base date
                // In 1904 system, serial 0 = 1904-01-01
                DateTime baseDate1904 = new DateTime(1904, 1, 1);
                DateTime computedDateA1 = baseDate1904.AddDays(serialA1);
                DateTime computedDateA2 = baseDate1904.AddDays(serialA2);
                Console.WriteLine($"Recomputed Date from serial A1: {computedDateA1:MM/dd/yyyy}");
                Console.WriteLine($"Recomputed Date from serial A2: {computedDateA2:MM/dd/yyyy}");

                // Demonstrate handling of a negative serial (date before 1904-01-01)
                Cell cellB1 = cells["B1"];
                cellB1.PutValue(-1.0); // One day before the 1904 base date
                cellB1.SetStyle(dateStyle);
                Console.WriteLine();
                Console.WriteLine($"Cell B1 negative serial (-1) displayed as date: {cellB1.StringValue}");
                Console.WriteLine($"Cell B1 internal double value: {cellB1.DoubleValue}");

                // Save the workbook for visual inspection
                string outputPath = "Date1904Demo.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine();
                Console.WriteLine($"Workbook saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
