// Title: Encrypt an Excel workbook with a strong password and enforce password‑complexity rules using Aspose.Cells for .NET
// Common Searches: how to set a password on an Aspose.Cells workbook in C# | c# validate Excel password complexity before saving with Aspose.Cells | check if an Excel file saved with Aspose.Cells is encrypted | open a password‑protected workbook using Aspose.Cells LoadOptions in C# | example of password complexity regex for Excel encryption in .NET
// Tags: Aspose.Cells workbook password encryption C# | Workbook.Settings.Password property usage | LoadOptions.Password for opening protected Excel | Workbook.Settings.IsEncrypted verification | password complexity validation regex .NET

using System;
using System.IO;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace WorkbookEncryptionDemo
{
    // The sample demonstrates creating a new Workbook, validating a strong password with regex rules, applying the password via Workbook.Settings.Password (which encrypts the file), saving it as an XLSX, confirming encryption using Workbook.Settings.IsEncrypted, and loading the protected workbook with correct and incorrect passwords using LoadOptions.Password.
    class Program
    {
        // Define the path for the encrypted workbook
        private const string EncryptedFilePath = "EncryptedWorkbook.xlsx";

        static void Main(string[] args)
        {
            // Example strong password (you can replace this with user input)
            string password = "Str0ng!Passw0rd#2024";

            Console.WriteLine("Starting workbook encryption demo...");

            // Verify password complexity before applying it
            if (!IsPasswordComplex(password, out string complexityMessage))
            {
                Console.WriteLine("Password does not meet complexity requirements:");
                Console.WriteLine(complexityMessage);
                return;
            }

            Console.WriteLine("Password meets complexity requirements.");

            // Create, encrypt, and save the workbook
            CreateAndEncryptWorkbook(password);

            // Verify that the workbook is indeed encrypted
            VerifyWorkbookEncryption();

            // Attempt to open the encrypted workbook using the correct password
            LoadWorkbookWithPassword(password);

            // Attempt to open the encrypted workbook using an incorrect password (should fail)
            LoadWorkbookWithPassword("WrongPassword123!");

            Console.WriteLine("Demo completed.");
        }

        private static bool IsPasswordComplex(string password, out string message)
        {
            var errors = new System.Collections.Generic.List<string>();

            if (string.IsNullOrEmpty(password) || password.Length < 8)
                errors.Add("- Minimum length of 8 characters.");

            if (!Regex.IsMatch(password, @"[A-Z]"))
                errors.Add("- At least one uppercase letter.");

            if (!Regex.IsMatch(password, @"[a-z]"))
                errors.Add("- At least one lowercase letter.");

            if (!Regex.IsMatch(password, @"\d"))
                errors.Add("- At least one digit.");

            if (!Regex.IsMatch(password, @"[\W_]"))
                errors.Add("- At least one special character (e.g., !@#$%).");

            if (errors.Count == 0)
            {
                message = string.Empty;
                return true;
            }

            message = string.Join(Environment.NewLine, errors);
            return false;
        }

        /// <summary>
        /// Creates a simple workbook, sets a strong password, and saves it encrypted.
        /// </summary>
        private static void CreateAndEncryptWorkbook(string password)
        {
            try
            {
                // Initialize a new workbook
                using (Workbook workbook = new Workbook())
                {
                    // Add some sample data
                    Worksheet sheet = workbook.Worksheets[0];
                    sheet.Name = "Data";
                    sheet.Cells["A1"].PutValue("Item");
                    sheet.Cells["B1"].PutValue("Quantity");
                    sheet.Cells["A2"].PutValue("Apples");
                    sheet.Cells["B2"].PutValue(10);
                    sheet.Cells["A3"].PutValue("Oranges");
                    sheet.Cells["B3"].PutValue(15);

                    // Set the workbook password (this encrypts the file)
                    workbook.Settings.Password = password;

                    // Save the encrypted workbook
                    workbook.Save(EncryptedFilePath, SaveFormat.Xlsx);
                }

                Console.WriteLine($"Workbook encrypted and saved to '{EncryptedFilePath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error during workbook creation/encryption: {ex.Message}");
                throw;
            }
        }

        /// <summary>
        /// Loads the saved workbook without a password to confirm that it is encrypted.
        /// </summary>
        private static void VerifyWorkbookEncryption()
        {
            try
            {
                // Load the workbook without providing a password
                Workbook wb = new Workbook(EncryptedFilePath);
                bool isEncrypted = wb.Settings.IsEncrypted;
                Console.WriteLine($"Workbook.IsEncrypted property reports: {isEncrypted}");

                if (!isEncrypted)
                {
                    Console.WriteLine("Warning: The workbook does not appear to be encrypted.");
                }
                else
                {
                    Console.WriteLine("Encryption verification succeeded: workbook is encrypted.");
                }
            }
            catch (Exception ex)
            {
                // Expected exception when trying to open an encrypted file without a password
                Console.WriteLine($"Expected error when opening encrypted workbook without password: {ex.Message}");
            }
        }

        /// <summary>
        /// Attempts to load the encrypted workbook using the supplied password.
        /// </summary>
        private static void LoadWorkbookWithPassword(string passwordToUse)
        {
            Console.WriteLine($"Attempting to load workbook with password: '{passwordToUse}'");
            try
            {
                LoadOptions loadOptions = new LoadOptions
                {
                    Password = passwordToUse
                };

                using (Workbook wb = new Workbook(EncryptedFilePath, loadOptions))
                {
                    Console.WriteLine("Workbook opened successfully.");
                    Console.WriteLine($"IsEncrypted flag after load: {wb.Settings.IsEncrypted}");
                    // Display a cell value to prove data integrity
                    string item = wb.Worksheets[0].Cells["A2"].StringValue;
                    Console.WriteLine($"Sample cell value (A2): {item}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to open workbook with provided password. Error: {ex.Message}");
            }
        }
    }
}
