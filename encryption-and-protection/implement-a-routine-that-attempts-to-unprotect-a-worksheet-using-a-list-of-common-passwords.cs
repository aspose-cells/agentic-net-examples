using System;
using System.Collections.Generic;
using Aspose.Cells;

namespace AsposeCellsUnprotectDemo
{
    class Program
    {
        // Attempts to unprotect the given worksheet using a list of passwords.
        // Returns true if the worksheet was successfully unprotected, otherwise false.
        static bool TryUnprotectWorksheet(Worksheet sheet, IEnumerable<string> passwords)
        {
            foreach (var pwd in passwords)
            {
                try
                {
                    // Attempt to unprotect with the current password.
                    sheet.Unprotect(pwd);
                    
                    // If no exception is thrown, the password was correct.
                    Console.WriteLine($"Worksheet unprotected with password: \"{pwd}\"");
                    return true;
                }
                catch (CellsException)
                {
                    // Incorrect password – continue to the next one.
                }
            }

            // None of the passwords worked.
            Console.WriteLine("Failed to unprotect the worksheet with the provided passwords.");
            return false;
        }

        static void Main(string[] args)
        {
            // Load the workbook (replace with your actual file path).
            Workbook workbook = new Workbook("protected.xlsx");

            // Get the first worksheet (or any specific worksheet you need).
            Worksheet sheet = workbook.Worksheets[0];

            // List of common passwords to try.
            List<string> commonPasswords = new List<string>
            {
                "password",
                "123456",
                "admin",
                "letmein",
                "welcome",
                "1234",
                "12345",
                "12345678",
                "qwerty",
                "abc123"
            };

            // Attempt to unprotect the worksheet.
            bool success = TryUnprotectWorksheet(sheet, commonPasswords);

            // If unprotected, you can proceed with further processing.
            if (success)
            {
                // Example: modify a cell after unprotecting.
                sheet.Cells["A1"].PutValue("Unprotected!");
            }

            // Save the workbook (replace with your desired output path).
            workbook.Save("output.xlsx");
        }
    }
}