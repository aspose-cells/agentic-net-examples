using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Determine the output path. If a command‑line argument is supplied, treat it as the full UNC or local path.
        // Otherwise, fall back to a local file in the current directory.
        string outputPath;
        if (args.Length > 0)
        {
            outputPath = args[0];
            Console.WriteLine("Output path supplied: " + outputPath);
        }
        else
        {
            outputPath = Path.Combine(Environment.CurrentDirectory, "EncryptedWorkbook.xlsx");
            Console.WriteLine("No output path supplied. Using default local path: " + outputPath);
        }

        // Validate that the path is absolute (required for network shares as well)
        if (!Path.IsPathRooted(outputPath))
        {
            Console.Error.WriteLine("Error: The provided path is not absolute: " + outputPath);
            return;
        }

        try
        {
            // ------------------------------------------------------------
            // 1. Create a new workbook and populate it with sample data.
            // ------------------------------------------------------------
            using (Workbook workbook = new Workbook())
            {
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Name = "SampleData";

                sheet.Cells["A1"].PutValue("Hello");
                sheet.Cells["B1"].PutValue("World");
                sheet.Cells["A2"].PutValue(DateTime.Now);

                // ------------------------------------------------------------
                // 2. Apply password protection and strong encryption.
                // ------------------------------------------------------------
                const string password = "MySecretPassword";
                workbook.Settings.Password = password; // Password required to open the file.

                // Use strong cryptographic provider with a 128‑bit key.
                workbook.SetEncryptionOptions(EncryptionType.StrongCryptographicProvider, 128);

                // ------------------------------------------------------------
                // 3. Ensure the target directory exists (network share or local).
                // ------------------------------------------------------------
                string directory = Path.GetDirectoryName(outputPath);
                if (!Directory.Exists(directory))
                {
                    Directory.CreateDirectory(directory);
                    Console.WriteLine("Created directory: " + directory);
                }

                // ------------------------------------------------------------
                // 4. Save the encrypted workbook to the specified location.
                // ------------------------------------------------------------
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine("Workbook saved successfully to: " + outputPath);
            }

            // ------------------------------------------------------------
            // 5. Verify that encryption is preserved by loading with the password.
            // ------------------------------------------------------------
            LoadOptions loadOptions = new LoadOptions
            {
                Password = "MySecretPassword"
            };

            using (Workbook loaded = new Workbook(outputPath, loadOptions))
            {
                Console.WriteLine("Workbook loaded successfully with the password. Encryption confirmed.");
                // Display a cell value to prove the content is intact.
                string cellValue = loaded.Worksheets[0].Cells["A1"].StringValue;
                Console.WriteLine("Cell A1 value after load: " + cellValue);
            }
        }
        catch (Exception ex)
        {
            Console.Error.WriteLine("An error occurred: " + ex.Message);
            Console.Error.WriteLine("StackTrace: " + ex.StackTrace);
        }
    }
}