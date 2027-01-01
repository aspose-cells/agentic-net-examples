// Title: How to read and print the workbook's calculation mode using Aspose.Cells for .NET (C#)
// Common Searches: C# Aspose.Cells get workbook calculation mode enum | retrieve current CalcModeType from Aspose.Cells workbook settings | display Aspose.Cells workbook calculation mode in console application | Aspose.Cells formula settings calculation mode default value | check calculation mode of a new workbook using Aspose.Cells
// Tags: Aspose.Cells workbook calculation mode | FormulaSettings.CalculationMode property | retrieve CalcModeType enum in C# | read workbook settings with Aspose.Cells | display calculation mode in console C#

using System;
using Aspose.Cells;

namespace AsposeCellsCalculationModeDemo
{
    // The example creates a new Workbook, accesses Settings.FormulaSettings.CalculationMode to obtain the current CalcModeType, and writes the enum value to the console, handling any exceptions that may occur.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Create a new workbook (empty workbook uses the default calculation mode)
                Workbook workbook = new Workbook();

                // Retrieve the current calculation mode from the workbook settings
                CalcModeType currentMode = workbook.Settings.FormulaSettings.CalculationMode;

                // Output the enum value to the console
                Console.WriteLine("Current workbook calculation mode: " + currentMode);
            }
            catch (Exception ex)
            {
                // In case something goes wrong, output the error details
                Console.WriteLine("An error occurred while retrieving the calculation mode:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
