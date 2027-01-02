using System;
using Aspose.Cells;

namespace AsposeCells1904DateSystemDemo
{
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // -------------------- Workbook using 1904 date system --------------------
                Workbook wb1904 = new Workbook();
                Worksheet sheet1904 = wb1904.Worksheets[0];
                Cells cells1904 = sheet1904.Cells;

                // Enable 1904 date system for the workbook
                wb1904.Settings.Date1904 = true;

                // Put serial number 0 (represents 1904-01-01 in 1904 system) into A1
                cells1904["A1"].PutValue(0.0);

                // Apply built‑in date format (index 14 = "m/d/yyyy")
                Style dateStyle1904 = wb1904.CreateStyle();
                dateStyle1904.Number = 14;
                cells1904["A1"].SetStyle(dateStyle1904);

                // Recalculate formulas (none here, but ensures settings are applied)
                wb1904.CalculateFormula();

                Console.WriteLine("Using 1904 date system:");
                Console.WriteLine($"Cell A1 raw value: {cells1904["A1"].Value}");
                Console.WriteLine($"Cell A1 displayed value: {cells1904["A1"].StringValue}");

                // -------------------- Workbook using default 1900 date system --------------------
                Workbook wb1900 = new Workbook();
                Worksheet sheet1900 = wb1900.Worksheets[0];
                Cells cells1900 = sheet1900.Cells;

                // Default is 1900 system (Date1904 = false)
                cells1900["A1"].PutValue(0.0);
                Style dateStyle1900 = wb1900.CreateStyle();
                dateStyle1900.Number = 14;
                cells1900["A1"].SetStyle(dateStyle1900);

                // Recalculate formulas
                wb1900.CalculateFormula();

                Console.WriteLine();
                Console.WriteLine("Using default 1900 date system:");
                Console.WriteLine($"Cell A1 raw value: {cells1900["A1"].Value}");
                Console.WriteLine($"Cell A1 displayed value: {cells1900["A1"].StringValue}");

                // Save both workbooks for visual verification (optional)
                wb1904.Save("Workbook_1904DateSystem.xlsx", SaveFormat.Xlsx);
                wb1900.Save("Workbook_1900DateSystem.xlsx", SaveFormat.Xlsx);

                Console.WriteLine();
                Console.WriteLine("Workbooks saved as 'Workbook_1904DateSystem.xlsx' and 'Workbook_1900DateSystem.xlsx'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}