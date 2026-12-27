using System;
using Aspose.Cells;

class WorksheetProtectionDemo
{
    static void Main()
    {
        try
        {
            // Create a source workbook and add some data
            Workbook sourceWorkbook = new Workbook();
            Worksheet sourceSheet = sourceWorkbook.Worksheets[0];
            sourceSheet.Name = "ProtectedSheet";
            sourceSheet.Cells["A1"].PutValue("Sensitive Data");
            sourceSheet.Cells["A2"].PutValue(12345);

            // Protect the worksheet with a password.
            // The third argument (oldPassword) is not required here, so pass null.
            sourceSheet.Protect(ProtectionType.All, "SecretPassword", null);

            // Save the source workbook (optional, for verification)
            sourceWorkbook.Save("SourceWorkbook.xlsx");

            // Create a new workbook where the sheet will be copied
            Workbook destinationWorkbook = new Workbook();

            // Copy the protected worksheet by name (AddCopy expects a sheet name)
            destinationWorkbook.Worksheets.AddCopy(sourceSheet.Name);

            // Save the destination workbook to observe the result
            destinationWorkbook.Save("DestinationWorkbook.xlsx");

            // Demonstrate that the copied sheet is still protected by trying to unprotect without a password
            Worksheet copiedSheet = destinationWorkbook.Worksheets["ProtectedSheet"];
            try
            {
                // This will throw an exception because the password is required
                copiedSheet.Unprotect();
            }
            catch (Exception ex)
            {
                Console.WriteLine("Unable to unprotect the copied sheet without a password: " + ex.Message);
            }

            // Properly unprotect using the correct password (optional)
            copiedSheet.Unprotect("SecretPassword");
            Console.WriteLine("Copied sheet successfully unprotected with the correct password.");
        }
        catch (Exception ex)
        {
            Console.WriteLine("An unexpected error occurred: " + ex.Message);
        }
    }
}