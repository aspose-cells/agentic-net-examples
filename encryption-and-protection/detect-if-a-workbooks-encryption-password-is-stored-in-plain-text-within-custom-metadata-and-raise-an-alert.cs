// Title: Check for plain‑text encryption password in Excel workbook custom document properties using Aspose.Cells for .NET
// Common Searches: Aspose.Cells C# detect plain text password in custom document properties of an Excel file | how to raise an alert when workbook encryption password appears in custom metadata with Aspose.Cells | C# code to verify that an Excel workbook password is not exposed in custom properties | read workbook.Settings.Password and compare with custom properties using Aspose.Cells | identify password leakage in Excel custom document properties using Aspose.Cells .NET
// Tags: custom property password detection Aspose.Cells | Excel encryption password exposure .NET | Aspose.Cells workbook settings verification | C# workbook metadata security audit | password leakage detection in Excel

using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookPasswordMetadataChecker
{
    // The example loads an Excel workbook with Aspose.Cells, retrieves the encryption password and encryption status from workbook.Settings, and scans all custom document properties. It warns when a property name contains the word "password" and raises an alert if any string‑valued property matches the workbook's encryption password, indicating plain‑text storage. It also notes encrypted workbooks without a retrieved password, handles Aspose.Cells‑specific and general exceptions, and disposes the workbook properly.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate input arguments
            if (args.Length == 0)
            {
                Console.WriteLine("Usage: WorkbookPasswordMetadataChecker <path-to-workbook>");
                return;
            }

            string workbookPath = args[0];

            // Prevent FileNotFoundException
            if (!File.Exists(workbookPath))
            {
                Console.WriteLine($"Error: File not found - {workbookPath}");
                return;
            }

            Workbook workbook = null;
            try
            {
                // Load the workbook (metadata can be read even if the file is encrypted)
                workbook = new Workbook(workbookPath);

                // Retrieve encryption password (if any) from workbook settings
                string encryptionPassword = workbook.Settings.Password;
                bool isEncrypted = workbook.Settings.IsEncrypted;

                bool alertRaised = false;

                // Examine custom document properties for plain‑text password exposure
                foreach (var prop in workbook.CustomDocumentProperties)
                {
                    // Check if the property name suggests a password
                    if (prop.Name.IndexOf("password", StringComparison.OrdinalIgnoreCase) >= 0)
                    {
                        Console.WriteLine($"[Warning] Custom property \"{prop.Name}\" may contain a password in plain text.");
                        alertRaised = true;
                    }

                    // If the workbook has an encryption password, compare it with any string property value
                    if (!string.IsNullOrEmpty(encryptionPassword) && prop.Value is string propValue && !string.IsNullOrEmpty(propValue))
                    {
                        if (propValue.Equals(encryptionPassword, StringComparison.Ordinal))
                        {
                            Console.WriteLine($"[Alert] Encryption password is stored in plain text in custom property \"{prop.Name}\".");
                            alertRaised = true;
                        }
                    }
                }

                // Additional sanity check for encrypted workbooks without a retrieved password
                if (isEncrypted && string.IsNullOrEmpty(encryptionPassword))
                {
                    Console.WriteLine("Note: Workbook is encrypted but no password is set in Settings. Unable to verify plain‑text storage.");
                }

                if (!alertRaised)
                {
                    Console.WriteLine("No plain‑text password exposure detected in custom metadata.");
                }
            }
            catch (CellsException cex)
            {
                Console.WriteLine($"Aspose.Cells error: {cex.Message}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unexpected error: {ex.Message}");
            }
            finally
            {
                // Clean up resources
                workbook?.Dispose();
            }
        }
    }
}
