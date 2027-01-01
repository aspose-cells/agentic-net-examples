using System;
using System.Text.RegularExpressions;
using Aspose.Cells;

namespace CustomPasswordValidatorDemo
{
    class Program
    {
        // Minimum password length
        private const int MinLength = 8;

        // Regular expressions for character categories
        private static readonly Regex UpperCaseRegex = new Regex("[A-Z]");
        private static readonly Regex LowerCaseRegex = new Regex("[a-z]");
        private static readonly Regex DigitRegex = new Regex("[0-9]");
        private static readonly Regex SpecialCharRegex = new Regex("[^a-zA-Z0-9]");

        static void Main(string[] args)
        {
            try
            {
                // Prompt user for a password to protect the worksheet
                Console.Write("Enter password to protect the worksheet: ");
                string password = Console.ReadLine();

                // Validate password according to custom rules
                if (!IsValidPassword(password, out string validationMessage))
                {
                    Console.WriteLine("Password validation failed:");
                    Console.WriteLine(validationMessage);
                    Console.WriteLine("Worksheet will NOT be protected.");
                    return;
                }

                // Create a new workbook and access the first worksheet
                Workbook workbook = new Workbook();
                Worksheet worksheet = workbook.Worksheets[0];

                // Populate some sample data
                worksheet.Cells["A1"].PutValue("Item");
                worksheet.Cells["B1"].PutValue("Price");
                worksheet.Cells["A2"].PutValue("Apple");
                worksheet.Cells["B2"].PutValue(2.5);
                worksheet.Cells["A3"].PutValue("Orange");
                worksheet.Cells["B3"].PutValue(1.8);
                worksheet.Cells["A4"].PutValue("Total:");
                worksheet.Cells["B4"].Formula = "=SUM(B2:B3)";

                // Calculate formulas so that the total is evaluated
                workbook.CalculateFormula();

                // Apply protection with the validated password
                worksheet.Protection.AllowDeletingColumn = false;
                worksheet.Protection.AllowDeletingRow = false;
                worksheet.Protection.Password = password;
                worksheet.Protect(ProtectionType.All);

                // Save the workbook
                string outputPath = "ProtectedWorksheet.xlsx";
                workbook.Save(outputPath, SaveFormat.Xlsx);
                Console.WriteLine($"Worksheet protected and saved to '{outputPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"An unexpected error occurred: {ex.Message}");
            }
        }

        /// <summary>
        /// Validates the password against custom rules:
        /// - Minimum length
        /// - At least one uppercase letter
        /// - At least one lowercase letter
        /// - At least one digit
        /// - At least one special character
        /// </summary>
        /// <param name="password">Password string to validate.</param>
        /// <param name="message">Detailed validation message.</param>
        /// <returns>True if password meets all criteria; otherwise false.</returns>
        private static bool IsValidPassword(string password, out string message)
        {
            var errors = new System.Collections.Generic.List<string>();

            if (string.IsNullOrEmpty(password) || password.Length < MinLength)
                errors.Add($"- Minimum length of {MinLength} characters required.");

            if (!UpperCaseRegex.IsMatch(password))
                errors.Add("- At least one uppercase letter required.");

            if (!LowerCaseRegex.IsMatch(password))
                errors.Add("- At least one lowercase letter required.");

            if (!DigitRegex.IsMatch(password))
                errors.Add("- At least one digit required.");

            if (!SpecialCharRegex.IsMatch(password))
                errors.Add("- At least one special character required.");

            if (errors.Count == 0)
            {
                message = string.Empty;
                return true;
            }

            message = string.Join(Environment.NewLine, errors);
            return false;
        }
    }
}