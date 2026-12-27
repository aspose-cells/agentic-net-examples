using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main()
    {
        try
        {
            // Create a new workbook (contains one default worksheet)
            Workbook workbook = new Workbook();

            // Get reference to the first worksheet and give it a meaningful name
            Worksheet sheet = workbook.Worksheets[0];
            sheet.Name = "ProtectedSheet";

            // Protect the worksheet (no password). Use ProtectionType.All to protect all aspects.
            sheet.Protect(ProtectionType.All);

            // Ensure the password is empty (Aspose may store null when no password is set)
            sheet.Protection.Password = string.Empty;

            // Check and display the protection status
            bool isProtected = sheet.IsProtected;
            Console.WriteLine("Worksheet protected: " + isProtected);

            // The password stored in the protection object should be empty
            string storedPassword = sheet.Protection.Password ?? string.Empty;
            Console.WriteLine("Stored password length: " + storedPassword.Length); // Expected: 0

            // Save the workbook to a memory stream (no file I/O needed for the test)
            using (MemoryStream ms = new MemoryStream())
            {
                workbook.Save(ms, SaveFormat.Xlsx);
                Console.WriteLine("Workbook saved to memory stream. Size (bytes): " + ms.Length);
            }
        }
        catch (Exception ex)
        {
            Console.WriteLine("An error occurred: " + ex.Message);
        }
    }
}