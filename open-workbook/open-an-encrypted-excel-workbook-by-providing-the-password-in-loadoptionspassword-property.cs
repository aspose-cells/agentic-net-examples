// Title: How to open a password‑protected Excel workbook with Aspose.Cells in C# using LoadOptions.Password
// Common Searches: C# example for loading an encrypted .xlsx file with Aspose.Cells using a password | Aspose.Cells LoadOptions.Password usage to read a protected Excel workbook | Open password protected Excel workbook programmatically with Aspose.Cells in .NET | Decrypt an encrypted Excel file and save without password using Aspose.Cells C# | Read cell value from a password‑protected workbook using Aspose.Cells LoadOptions
// Tags: Aspose.Cells LoadOptions password | open encrypted Excel workbook C# | decrypt Excel file Aspose.Cells | read cell from protected workbook | save workbook without password Aspose.Cells

using System;
using Aspose.Cells;

namespace OpenEncryptedWorkbook
{
    // The sample verifies the encrypted Excel file exists, creates a LoadOptions object with the workbook password, and loads the workbook via Aspose.Cells. It reads the value of cell A1 from the first worksheet, prints it, and then saves a decrypted copy of the workbook to a new .xlsx file, handling exceptions such as incorrect passwords.
    class Program
    {
        static void Main(string[] args)
        {
            // Path to the encrypted Excel file.
            // Replace this with the actual path to your password‑protected workbook.
            string inputFile = "encrypted.xlsx";

            // The password that protects the workbook.
            // Replace this with the correct password for your file.
            string workbookPassword = "MySecretPassword";

            // Verify that the input file exists.
            if (!System.IO.File.Exists(inputFile))
            {
                Console.WriteLine($"Error: The file \"{inputFile}\" does not exist.");
                return;
            }

            try
            {
                // Create LoadOptions and set the password.
                LoadOptions loadOptions = new LoadOptions
                {
                    // The Password property is used for opening encrypted workbooks.
                    Password = workbookPassword
                };

                // Load the workbook using the specified LoadOptions.
                Workbook workbook = new Workbook(inputFile, loadOptions);

                // Access the first worksheet.
                Worksheet sheet = workbook.Worksheets[0];

                // Read the value of cell A1 (or any cell you wish to inspect).
                Cell cell = sheet.Cells["A1"];
                Console.WriteLine($"Successfully opened the workbook. Value of A1: {cell.StringValue}");

                // Optionally, you can save the workbook to a new file without password
                // to demonstrate that it has been decrypted.
                string outputFile = "decrypted_output.xlsx";
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved without password to \"{outputFile}\".");
            }
            catch (Exception ex)
            {
                // Any exception (including wrong password) will be caught here.
                Console.WriteLine("Failed to open the encrypted workbook.");
                Console.WriteLine($"Exception: {ex.Message}");
            }
        }
    }
}
