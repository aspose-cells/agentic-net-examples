// Title: Decrypt a password‑protected XLSX workbook and save it as an unencrypted file using Aspose.Cells for .NET
// Common Searches: how to load a password protected Excel file with Aspose.Cells C# and remove the password | Aspose.Cells C# example to open encrypted .xlsx and save as plain workbook | remove workbook encryption programmatically with Aspose.Cells .NET | decrypt Excel workbook using LoadOptions password Aspose.Cells | C# code to read protected XLSX and export unprotected version
// Tags: Aspose.Cells load encrypted xlsx with password | Aspose.Cells remove workbook password C# | save unprotected Excel file Aspose.Cells | Workbook LoadOptions password property | decrypt Excel workbook using Aspose.Cells .NET

using System;
using System.IO;
using Aspose.Cells;

namespace DecryptWorkbookExample
{
    // The sample reads three command‑line arguments, verifies the encrypted file exists, creates a LoadOptions object with the supplied password, loads the protected workbook via Aspose.Cells, and then saves it without a password, producing an unencrypted XLSX file while handling any exceptions.
    class Program
    {
        /// <param name="args">
        /// args[0] - Path to the encrypted input workbook (e.g., "encrypted.xlsx")
        /// args[1] - Password for the encrypted workbook
        /// args[2] - Path for the decrypted output workbook (e.g., "decrypted.xlsx")
        /// </param>
        static void Main(string[] args)
        {
            if (args.Length != 3)
            {
                Console.WriteLine("Usage: DecryptWorkbookExample <encrypted_input_path> <password> <decrypted_output_path>");
                return;
            }

            string inputPath = args[0];
            string password = args[1];
            string outputPath = args[2];

            if (!File.Exists(inputPath))
            {
                Console.WriteLine($"Error: Input file \"{inputPath}\" does not exist.");
                return;
            }

            try
            {
                // Configure load options with the password for the encrypted file
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);
                loadOptions.Password = password;

                // Load the encrypted workbook
                Workbook workbook = new Workbook(inputPath, loadOptions);

                // At this point the workbook is loaded in memory without encryption.
                // Saving it without specifying a password will produce an unprotected file.
                workbook.Save(outputPath, SaveFormat.Xlsx);

                Console.WriteLine($"Successfully decrypted \"{inputPath}\" and saved as \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while processing the workbook:");
                Console.WriteLine(ex.Message);
            }
        }
    }
}
