// Title: Detect ODS spreadsheet encryption status and retrieve the algorithm name with Aspose.Cells for .NET (C#)
// Common Searches: how to programmatically check if an ODS file is encrypted using Aspose.Cells in C# | Aspose.Cells C# determine encryption algorithm of an ODS workbook | detect ODS file protection type without providing a password with Aspose.Cells | C# load ODS spreadsheet and read encryption settings via Aspose.Cells | identify encryption algorithm of an ODS document using Aspose.Cells .NET API
// Tags: Aspose.Cells ODS encryption detection | Workbook.Settings.IsEncrypted usage | load ODS workbook without password Aspose.Cells | determine ODS encryption algorithm .NET | C# ODS file protection detection

using System;
using System.IO;
using Aspose.Cells;

namespace OdsEncryptionDetector
{
    // The example loads an ODS file with Aspose.Cells using LoadOptions, checks Workbook.Settings.IsEncrypted to report whether the file is encrypted, and attempts to display the encryption algorithm name. Because the API does not expose the algorithm, the program indicates that the algorithm cannot be determined without the password, handling related exceptions gracefully.
    class Program
    {
        /// <param name="args">
        /// args[0] – path to the ODS file to be examined.
        /// </param>
        static void Main(string[] args)
        {
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: OdsEncryptionDetector <path-to-ods-file>");
                return;
            }

            string odsPath = args[0];

            // Verify that the file exists before attempting to load it.
            if (!File.Exists(odsPath))
            {
                Console.WriteLine($"Error: File not found – {odsPath}");
                return;
            }

            try
            {
                // Load the workbook without providing a password.
                // If the file is encrypted, Aspose.Cells will still load it,
                // but the Settings.IsEncrypted flag will be true.
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Ods);
                Workbook workbook = new Workbook(odsPath, loadOptions);

                // Check whether the workbook reports being encrypted.
                if (workbook.Settings.IsEncrypted)
                {
                    // The EncryptionAlgorithm property is not available in the current API.
                    // We can only report that the file is encrypted.
                    Console.WriteLine($"The ODS file \"{odsPath}\" is encrypted.");
                    Console.WriteLine("Encryption algorithm: Unable to determine (not exposed by the API).");
                }
                else
                {
                    Console.WriteLine($"The ODS file \"{odsPath}\" is NOT encrypted.");
                }
            }
            catch (Exception ex)
            {
                // If the file is encrypted and a password is required, Aspose.Cells
                // throws an exception indicating that a password is needed.
                // We can infer that the file is encrypted but we cannot determine
                // the algorithm without opening it with the correct password.
                if (ex.Message.Contains("Password", StringComparison.OrdinalIgnoreCase) ||
                    ex.Message.Contains("encrypted", StringComparison.OrdinalIgnoreCase))
                {
                    Console.WriteLine($"The ODS file \"{odsPath}\" appears to be encrypted, but a password is required to open it.");
                    Console.WriteLine("Unable to determine the encryption algorithm without the password.");
                }
                else
                {
                    Console.WriteLine($"An unexpected error occurred while processing the file: {ex.Message}");
                }
            }
        }
    }
}
