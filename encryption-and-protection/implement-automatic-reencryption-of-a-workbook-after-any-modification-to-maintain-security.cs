// Title: How to automatically re‑encrypt an Aspose.Cells workbook after each cell edit in C#
// Common Searches: C# Aspose.Cells re‑encrypt workbook after modifying a cell | Automatically re‑encrypt Excel file with password after each change using Aspose.Cells | Save Aspose.Cells workbook to a memory stream to enforce encryption in .NET | Update cell value while keeping workbook encrypted with Aspose.Cells C# | Reload encrypted workbook from stream to maintain security Aspose.Cells | How to keep an Excel workbook encrypted after each edit in C#
// Tags: Aspose.Cells automatic re‑encryption after cell edit | C# password protected workbook using Workbook.Settings | memory stream reload to enforce Excel encryption Aspose.Cells | re‑encrypt encrypted workbook on each modification .NET | secure workbook save with SaveFormat.Xlsx Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

namespace WorkbookReEncryptionDemo
{
    // The SecureWorkbook class wraps an Aspose.Cells Workbook, applies a password, and forces re‑encryption after every cell change by saving the workbook to a MemoryStream and reloading it with the same password. ModifyCell updates or creates a worksheet cell, then calls ReEncrypt, which writes the encrypted workbook to the stream, reloads it, and preserves the IsEncrypted flag. Save writes the final encrypted file to disk, and IsEncrypted reports the current encryption status.
    internal class SecureWorkbook : IDisposable
    {
        private Workbook _workbook;
        private readonly string _password;
        private readonly string _originalPath;

        /// <summary>
        /// Creates a SecureWorkbook instance.
        /// </summary>
        /// <param name="filePath">Path to an existing workbook or null to create a new one.</param>
        /// <param name="password">Password used for encryption.</param>
        public SecureWorkbook(string filePath, string password)
        {
            _password = password ?? throw new ArgumentNullException(nameof(password));
            _originalPath = filePath;

            try
            {
                if (!string.IsNullOrEmpty(filePath) && File.Exists(filePath))
                {
                    // Load existing workbook (if it is already encrypted, provide the password)
                    var loadOptions = new LoadOptions { Password = password };
                    _workbook = new Workbook(filePath, loadOptions);
                }
                else
                {
                    // Create a new workbook
                    _workbook = new Workbook();
                }

                // Ensure the workbook is encrypted with the supplied password
                _workbook.Settings.Password = _password;
                // Save once to embed the encryption flag
                ReEncrypt();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error initializing SecureWorkbook: {ex.Message}");
                throw;
            }
        }

        /// <summary>
        /// Modifies a cell value in the specified worksheet.
        /// After the change the workbook is re‑encrypted automatically.
        /// </summary>
        /// <param name="sheetName">Name of the worksheet.</param>
        /// <param name="cellName">Cell address (e.g., "A1").</param>
        /// <param name="value">Value to put into the cell.</param>
        public void ModifyCell(string sheetName, string cellName, object value)
        {
            try
            {
                Worksheet sheet = _workbook.Worksheets[sheetName] ??
                                  _workbook.Worksheets.Add(sheetName);

                sheet.Cells[cellName].PutValue(value);
                Console.WriteLine($"Modified {sheetName}!{cellName} = {value}");

                // Re‑encrypt immediately after the modification
                ReEncrypt();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error modifying cell {sheetName}!{cellName}: {ex.Message}");
                throw;
            }
        }

        /// <summary>
        /// Saves the encrypted workbook to the specified path.
        /// </summary>
        /// <param name="outputPath">Destination file path.</param>
        public void Save(string outputPath)
        {
            try
            {
                // Ensure the password is still set before final save
                _workbook.Settings.Password = _password;
                _workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved securely to \"{outputPath}\".");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
                throw;
            }
        }

        /// <summary>
        /// Returns true if the workbook is currently encrypted.
        /// </summary>
        public bool IsEncrypted => _workbook.Settings.IsEncrypted;

        /// <summary>
        /// Performs the re‑encryption by saving to a memory stream and re‑loading.
        /// This forces Aspose.Cells to embed the encryption flag after each change.
        /// </summary>
        private void ReEncrypt()
        {
            try
            {
                // Ensure password is set before saving
                _workbook.Settings.Password = _password;

                using (MemoryStream ms = new MemoryStream())
                {
                    // Save the workbook (encrypted) into the stream
                    _workbook.Save(ms, SaveFormat.Xlsx);
                    ms.Position = 0;

                    // Reload the workbook from the encrypted stream
                    var loadOptions = new LoadOptions { Password = _password };
                    _workbook = new Workbook(ms, loadOptions);
                }

                Console.WriteLine($"Re‑encryption completed. IsEncrypted = {IsEncrypted}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during re‑encryption: {ex.Message}");
                throw;
            }
        }

        public void Dispose()
        {
            // Dispose of the workbook if needed (Aspose.Cells implements IDisposable via WorkbookSettings)
            _workbook?.Dispose();
        }
    }

    class Program
    {
        static void Main(string[] args)
        {
            const string password = "Secret123!";
            const string outputPath = "SecureWorkbook.xlsx";

            try
            {
                // Initialize a SecureWorkbook (creates a new workbook because we pass null)
                using (var secureWb = new SecureWorkbook(null, password))
                {
                    // Perform a series of modifications; each call triggers automatic re‑encryption
                    secureWb.ModifyCell("Sheet1", "A1", "Product");
                    secureWb.ModifyCell("Sheet1", "B1", "Price");
                    secureWb.ModifyCell("Sheet1", "A2", "Apple");
                    secureWb.ModifyCell("Sheet1", "B2", 2.5);
                    secureWb.ModifyCell("Sheet1", "A3", "Orange");
                    secureWb.ModifyCell("Sheet1", "B3", 1.8);

                    // Add a formula and recalculate
                    secureWb.ModifyCell("Sheet1", "A4", "Total:");
                    secureWb.ModifyCell("Sheet1", "B4", "=SUM(B2:B3)");
                    secureWb.ModifyCell("Sheet1", "C1", DateTime.Now); // just another change

                    // Verify encryption status before final save
                    Console.WriteLine($"Workbook encrypted before final save? {secureWb.IsEncrypted}");

                    // Save the final encrypted workbook
                    secureWb.Save(outputPath);
                }

                // Load the saved file to demonstrate that it remains encrypted
                var loadOptions = new LoadOptions { Password = password };
                var loadedWb = new Workbook(outputPath, loadOptions);
                Console.WriteLine($"Loaded workbook IsEncrypted: {loadedWb.Settings.IsEncrypted}");
                Console.WriteLine($"Author property (example of other settings): {loadedWb.Settings.Author}");
                loadedWb.Dispose();
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Unhandled exception: {ex.Message}");
            }
        }
    }
}
