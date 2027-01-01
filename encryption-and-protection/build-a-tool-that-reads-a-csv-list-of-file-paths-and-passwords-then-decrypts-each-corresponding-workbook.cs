using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookDecryptor
{
    class Program
    {
        static void Main(string[] args)
        {
            // Expect the first argument to be the path of the CSV file.
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: WorkbookDecryptor <csvFilePath>");
                return;
            }

            string csvPath = args[0];

            if (!File.Exists(csvPath))
            {
                Console.WriteLine($"CSV file not found: {csvPath}");
                return;
            }

            // Read all lines from the CSV. Each line: <filePath>,<password>
            string[] lines = File.ReadAllLines(csvPath);

            foreach (string line in lines)
            {
                // Skip empty lines
                if (string.IsNullOrWhiteSpace(line))
                    continue;

                // Split by comma (basic CSV handling; assumes no commas inside fields)
                string[] parts = line.Split(new[] { ',' }, 2);
                if (parts.Length != 2)
                {
                    Console.WriteLine($"Invalid line format (expected two columns): {line}");
                    continue;
                }

                string workbookPath = parts[0].Trim();
                string password = parts[1].Trim();

                if (!File.Exists(workbookPath))
                {
                    Console.WriteLine($"Workbook not found: {workbookPath}");
                    continue;
                }

                try
                {
                    // Load the encrypted workbook using the supplied password.
                    LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);
                    loadOptions.Password = password;

                    Workbook workbook = new Workbook(workbookPath, loadOptions);

                    // Remove the password protection.
                    workbook.Settings.Password = null; // or string.Empty

                    // Save the workbook, overwriting the original file.
                    workbook.Save(workbookPath);

                    Console.WriteLine($"Successfully decrypted: {workbookPath}");
                }
                catch (Exception ex)
                {
                    Console.WriteLine($"Failed to decrypt {workbookPath}: {ex.Message}");
                }
            }
        }
    }
}