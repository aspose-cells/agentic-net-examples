using System;
using Aspose.Cells;

namespace RemoveWorkbookProtection
{
    class Program
    {
        static void Main(string[] args)
        {
            // Input workbook that is protected with an opening password and structure protection.
            // Adjust the file path and password as needed.
            const string inputFile = "protected.xlsx";
            const string outputFile = "unprotected.xlsx";
            const string password = "myPassword";

            try
            {
                // Load the workbook using the opening password.
                // The LoadOptions.Password property is used for encrypted workbooks.
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
                {
                    Password = password
                };

                Workbook workbook = new Workbook(inputFile, loadOptions);
                Console.WriteLine("Workbook loaded successfully.");

                // Remove structure protection.
                // If the workbook was protected with a password, supply the same password.
                // This call clears the "Structure" protection flag.
                workbook.Unprotect(password);
                Console.WriteLine("Structure protection removed.");

                // Save the workbook without any password (i.e., remove opening encryption as well).
                // By not setting a password in SaveOptions, the file will be saved unencrypted.
                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved without protection to '{outputFile}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}