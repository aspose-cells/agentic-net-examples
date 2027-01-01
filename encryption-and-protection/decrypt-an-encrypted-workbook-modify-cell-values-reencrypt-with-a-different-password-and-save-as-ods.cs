// Title: Decrypt an encrypted XLSX workbook, edit cells, re‑encrypt with a new password, and save as ODS using Aspose.Cells for .NET
// Common Searches: C# load password‑protected XLSX with Aspose.Cells and change its password | update specific cells in an encrypted Excel file then export to ODS using Aspose.Cells | how to re‑encrypt a workbook with a new password after modifying data in C# | convert encrypted Excel workbook to ODS while applying a new password with Aspose.Cells
// Tags: load encrypted XLSX using LoadOptions Aspose.Cells | edit cell values programmatically Aspose.Cells | apply new workbook password Aspose.Cells | export workbook to ODS format Aspose.Cells | re‑encrypt Excel file with different password Aspose.Cells

using System;
using Aspose.Cells;

namespace AsposeCellsEncryptionDemo
{
    // The example demonstrates loading an encrypted XLSX file using the original password via LoadOptions, updating cells A1, B2, and C3, assigning a new password to the workbook, and saving the result as an ODS file with Aspose.Cells for .NET, including proper error handling and resource disposal.
    class Program
    {
        static void Main(string[] args)
        {
            // Paths and passwords – adjust as needed.
            const string inputFilePath = "encrypted_input.xlsx";
            const string oldPassword = "oldPassword";
            const string newPassword = "newPassword";
            const string outputFilePath = "modified_output.ods";

            // Verify that the input file exists.
            if (!System.IO.File.Exists(inputFilePath))
            {
                Console.WriteLine($"Error: Input file \"{inputFilePath}\" does not exist.");
                return;
            }

            Workbook workbook = null;
            try
            {
                // Load the encrypted workbook using the old password.
                LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx)
                {
                    Password = oldPassword
                };
                workbook = new Workbook(inputFilePath, loadOptions);

                // Confirm that the workbook was indeed encrypted.
                Console.WriteLine($"Workbook loaded. IsEncrypted: {workbook.Settings.IsEncrypted}");

                // Modify some cell values.
                Worksheet sheet = workbook.Worksheets[0];
                sheet.Cells["A1"].PutValue("Modified Value");
                sheet.Cells["B2"].PutValue(DateTime.Now);
                sheet.Cells["C3"].Formula = "=SUM(1, 2, 3)";

                // Re‑encrypt the workbook with a new password.
                workbook.Settings.Password = newPassword;

                // Save the workbook as an ODS file.
                workbook.Save(outputFilePath, SaveFormat.Ods);
                Console.WriteLine($"Workbook successfully saved as ODS to \"{outputFilePath}\" with new password.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An error occurred: {ex.Message}");
                Console.WriteLine(ex.StackTrace);
            }
            finally
            {
                // Ensure resources are released.
                workbook?.Dispose();
            }
        }
    }
}
