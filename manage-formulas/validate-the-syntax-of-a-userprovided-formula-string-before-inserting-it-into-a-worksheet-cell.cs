using System;
using System.IO;
using Aspose.Cells;

namespace FormulaValidationDemo
{
    class Program
    {
        /// <summary>
        /// Entry point of the program.
        /// Validates a user‑provided Excel formula string before inserting it into a worksheet cell.
        /// </summary>
        /// <param name="args">Optional command‑line argument containing the formula.</param>
        static void Main(string[] args)
        {
            try
            {
                // ------------------------------------------------------------
                // 1. Obtain the formula string from the user (command line or console)
                // ------------------------------------------------------------
                string userFormula;

                if (args.Length > 0)
                {
                    userFormula = args[0];
                    Console.WriteLine($"Formula supplied via command line: {userFormula}");
                }
                else
                {
                    Console.Write("Enter an Excel formula (e.g. =SUM(A1:A5)): ");
                    userFormula = Console.ReadLine() ?? string.Empty;
                }

                if (string.IsNullOrWhiteSpace(userFormula))
                {
                    Console.WriteLine("No formula provided. Exiting.");
                    return;
                }

                // Ensure the formula starts with '=' as required by Aspose.Cells
                if (!userFormula.TrimStart().StartsWith("="))
                {
                    userFormula = "=" + userFormula.Trim();
                    Console.WriteLine($"Adjusted formula to start with '=': {userFormula}");
                }

                // ------------------------------------------------------------
                // 2. Create a workbook and get the first worksheet
                // ------------------------------------------------------------
                Workbook workbook = new Workbook(); // uses default Xlsx format
                Worksheet worksheet = workbook.Worksheets[0];
                Cells cells = worksheet.Cells;

                // ------------------------------------------------------------
                // 3. Validate the formula syntax using Worksheet.CalculateFormula(string)
                // ------------------------------------------------------------
                bool isValid = false;
                try
                {
                    // Calculate the formula in the context of cell A1.
                    object dummyResult = worksheet.CalculateFormula(userFormula);
                    isValid = true;
                    Console.WriteLine("Formula syntax is valid.");
                    Console.WriteLine($"Sample calculation result: {dummyResult}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine("Formula validation failed.");
                    Console.WriteLine($"Error: {ex.Message}");
                }

                // ------------------------------------------------------------
                // 4. If valid, insert the formula into a cell and recalculate the worksheet
                // ------------------------------------------------------------
                if (isValid)
                {
                    // Insert the formula into cell B2 (row 1, column 1)
                    Cell targetCell = cells["B2"];
                    targetCell.Formula = userFormula;

                    // Recalculate all formulas in the workbook
                    workbook.CalculateFormula();

                    Console.WriteLine($"Formula inserted into cell B2. Calculated value: {targetCell.StringValue}");

                    // ------------------------------------------------------------
                    // 5. Save the workbook to disk
                    // ------------------------------------------------------------
                    string outputPath = "ValidatedFormulaDemo.xlsx";
                    try
                    {
                        workbook.Save(outputPath, SaveFormat.Xlsx);
                        Console.WriteLine($"Workbook saved successfully to '{outputPath}'.");
                    }
                    catch (Exception saveEx)
                    {
                        Console.WriteLine($"Failed to save workbook: {saveEx.Message}");
                    }
                }
                else
                {
                    Console.WriteLine("The formula was not inserted because it is invalid.");
                }
            }
            catch (Exception ex)
            {
                // Catch any unexpected errors to prevent the application from crashing
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
            }
        }
    }
}