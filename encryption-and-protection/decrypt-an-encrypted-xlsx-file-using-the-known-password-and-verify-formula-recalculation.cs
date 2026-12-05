// Title: Decrypt a password‑protected XLSX workbook, recalculate its formulas, and save it unencrypted with Aspose.Cells for .NET
// Common Searches: asp.net load encrypted xlsx with password using Aspose.Cells LoadOptions | c# decrypt password protected Excel file and force formula calculation with Aspose.Cells | asp.net verify formula value in a specific cell after opening encrypted workbook | asp.net save decrypted workbook as plain xlsx using Aspose.Cells | asp.net handle incorrect password exception when opening encrypted Excel with Aspose.Cells
// Tags: open secured XLSX via Aspose.Cells API | trigger full formula recalculation in Aspose.Cells workbook | retrieve cell formula and evaluated value after decryption Aspose.Cells | export decrypted workbook to plain XLSX using Aspose.Cells | manage invalid password exception Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The sample loads an encrypted XLSX file with a known password using LoadOptions, forces a complete formula recalculation, reads the formula and calculated value of a target cell, saves the workbook as an unencrypted XLSX file, and demonstrates handling of incorrect‑password errors.
class Program
{
    static void Main(string[] args)
    {
        // Paths to the encrypted source file and the decrypted output file.
        const string encryptedFilePath = "encrypted.xlsx";
        const string decryptedFilePath = "decrypted.xlsx";

        // The known password for the encrypted workbook.
        const string password = "myPassword";

        // Verify that the encrypted file exists before attempting to load it.
        if (!File.Exists(encryptedFilePath))
        {
            Console.WriteLine($"Error: Encrypted file '{encryptedFilePath}' not found.");
            return;
        }

        try
        {
            // -----------------------------------------------------------------
            // 1. Load the encrypted workbook using LoadOptions with the password.
            // -----------------------------------------------------------------
            var loadOptions = new LoadOptions(LoadFormat.Xlsx)
            {
                Password = password // Set the password required to open the file.
            };

            Workbook workbook = new Workbook(encryptedFilePath, loadOptions);
            Console.WriteLine("Workbook loaded successfully with the provided password.");

            // ---------------------------------------------------------------
            // 2. Force formula recalculation to ensure all formulas are up‑to‑date.
            // ---------------------------------------------------------------
            workbook.CalculateFormula();
            Console.WriteLine("Formula recalculation completed.");

            // ---------------------------------------------------------------
            // 3. Verify a specific formula cell (example: B4) and display its value.
            // ---------------------------------------------------------------
            Worksheet sheet = workbook.Worksheets[0];
            Cells cells = sheet.Cells;

            // Adjust the cell reference as needed for your workbook.
            const string targetCellName = "B4";

            string formula = cells[targetCellName].Formula;
            if (string.IsNullOrEmpty(formula))
            {
                Console.WriteLine($"Cell {targetCellName} does not contain a formula.");
            }
            else
            {
                object calculatedValue = cells[targetCellName].Value;
                Console.WriteLine($"Cell {targetCellName} Formula: {formula}");
                Console.WriteLine($"Cell {targetCellName} Calculated Value: {calculatedValue}");
            }

            // ---------------------------------------------------------------
            // 4. Save the decrypted workbook (now plain XLSX) to a new file.
            // ---------------------------------------------------------------
            workbook.Save(decryptedFilePath, SaveFormat.Xlsx);
            Console.WriteLine($"Decrypted workbook saved to '{decryptedFilePath}'.");
        }
        catch (CellsException ex) when (ex.Message.Contains("password"))
        {
            // Handles incorrect password scenarios.
            Console.WriteLine("Failed to open the workbook: the supplied password is incorrect.");
        }
        catch (Exception ex)
        {
            // General exception handling for any other runtime errors.
            Console.WriteLine($"An unexpected error occurred: {ex.Message}");
        }
    }
}
