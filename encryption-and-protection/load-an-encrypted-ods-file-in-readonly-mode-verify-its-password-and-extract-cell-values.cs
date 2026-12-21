// Title: Read a password‑protected ODS workbook in read‑only mode and list its cell values with Aspose.Cells for .NET
// Common Searches: C# how to open an encrypted ODS workbook using Aspose.Cells LoadOptions | Aspose.Cells read‑only load password protected ODS file and iterate cells | verify ODS file password with Aspose.Cells and extract cell data in .NET | handle CellsException when opening a protected ODS spreadsheet in C# | list non‑empty cells from a password‑protected ODS workbook using Aspose.Cells
// Tags: Aspose.Cells LoadOptions password ODS | read‑only ODS workbook extraction C# | encrypted ODS workbook verification Aspose.Cells | iterate cells in protected ODS spreadsheet | CellsException handling for wrong ODS password

using System;
using System.IO;
using Aspose.Cells;

namespace EncryptedOdsReader
{
    // The example program accepts an ODS file path and password, checks the file's existence, and uses Aspose.Cells LoadOptions with the supplied password to open the encrypted workbook in read‑only mode. It confirms the workbook is encrypted, then iterates through each worksheet, outputting the sheet name, cell address, and value for every non‑null cell. Incorrect passwords raise a CellsException, which is caught and reported, while other errors are handled generically.
    class Program
    {
        static void Main(string[] args)
        {
            // ------------------------------------------------------------
            // Input handling
            // ------------------------------------------------------------
            string filePath;
            string password;

            if (args.Length >= 2)
            {
                filePath = args[0];
                password = args[1];
            }
            else
            {
                Console.Write("Enter the full path to the encrypted ODS file: ");
                filePath = Console.ReadLine()?.Trim();

                Console.Write("Enter the password for the ODS file: ");
                password = Console.ReadLine();
            }

            if (string.IsNullOrWhiteSpace(filePath) || string.IsNullOrWhiteSpace(password))
            {
                Console.WriteLine("File path and password must be provided.");
                return;
            }

            // ------------------------------------------------------------
            // Verify that the file exists before attempting to load
            // ------------------------------------------------------------
            if (!File.Exists(filePath))
            {
                Console.WriteLine($"The file \"{filePath}\" does not exist.");
                return;
            }

            // ------------------------------------------------------------
            // Load the encrypted ODS file (read‑only mode)
            // ------------------------------------------------------------
            try
            {
                // LoadOptions allows us to specify the password and format.
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Ods)
                {
                    // Password required to open the workbook.
                    Password = password
                    // LoadDataOnly is not available in this version; loading the workbook without
                    // modifying it effectively provides read‑only access.
                };

                // The Workbook constructor will throw if the password is incorrect.
                Workbook workbook = new Workbook(filePath, loadOptions);

                // Verify that the workbook reports being encrypted.
                Console.WriteLine($"Workbook loaded. IsEncrypted flag: {workbook.Settings.IsEncrypted}");

                // ------------------------------------------------------------
                // Extract and display cell values
                // ------------------------------------------------------------
                Console.WriteLine("\n--- Cell Values ---");
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    Cells cells = sheet.Cells;
                    int maxRow = cells.MaxDataRow;
                    int maxCol = cells.MaxDataColumn;

                    for (int row = 0; row <= maxRow; row++)
                    {
                        for (int col = 0; col <= maxCol; col++)
                        {
                            Cell cell = cells[row, col];
                            // Check for a non‑null value instead of using IsEmpty.
                            if (cell.Value != null)
                            {
                                // cell.Name returns the address like "A1"
                                Console.WriteLine($"Sheet: {sheet.Name}, Cell: {cell.Name}, Value: {cell.Value}");
                            }
                        }
                    }
                }

                Console.WriteLine("\nProcessing completed successfully.");
            }
            catch (CellsException ex)
            {
                // Thrown when the password is wrong or the file is corrupted.
                Console.WriteLine($"Failed to open the workbook. Reason: {ex.Message}");
                Console.WriteLine("Password verification failed.");
            }
            catch (Exception ex)
            {
                // Any other unexpected errors.
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
            }
        }
    }
}
