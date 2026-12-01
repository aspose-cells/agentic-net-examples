// Title: Encrypt an Excel workbook, save to a MemoryStream, and compare its size to an unencrypted workbook using Aspose.Cells for .NET
// Common Searches: how to encrypt an Excel workbook and save it to a MemoryStream with Aspose.Cells C# | retrieve stream length of password‑protected XLSX saved in memory using Aspose.Cells | compare file size of encrypted vs unencrypted workbook in Aspose.Cells .NET | load a password protected workbook from a MemoryStream with LoadOptions Aspose.Cells | measure encryption overhead of XLSX files using Aspose.Cells API
// Tags: encrypt workbook to memory stream Aspose.Cells | save encrypted xlsx to MemoryStream C# | load password protected workbook from stream Aspose.Cells | compare encrypted vs unencrypted workbook size .NET | encryption overhead measurement Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example creates a Workbook, adds sample data, applies a password to enable encryption, and saves the encrypted workbook to a MemoryStream as XLSX. It reads the stream length, reloads the workbook using LoadOptions with the same password to verify the IsEncrypted flag, then creates an identical unencrypted workbook, saves it to another MemoryStream, and logs both sizes to illustrate the size overhead introduced by encryption.
class Program
{
    static void Main()
    {
        try
        {
            // ------------------------------------------------------------
            // 1. Create a workbook and add some sample data
            // ------------------------------------------------------------
            Workbook encryptedWb = new Workbook();
            Worksheet sheet = encryptedWb.Worksheets[0];
            sheet.Cells["A1"].PutValue("Sample Text");
            sheet.Cells["B1"].PutValue(42);
            sheet.Cells["A2"].PutValue(DateTime.Now);

            // ------------------------------------------------------------
            // 2. Encrypt the workbook with a password
            // ------------------------------------------------------------
            const string password = "MySecretPwd123";
            encryptedWb.Settings.Password = password; // enables encryption

            // ------------------------------------------------------------
            // 3. Save the encrypted workbook to a MemoryStream
            // ------------------------------------------------------------
            using (MemoryStream encryptedStream = new MemoryStream())
            {
                encryptedWb.Save(encryptedStream, SaveFormat.Xlsx);
                long encryptedLength = encryptedStream.Length;
                Console.WriteLine($"Encrypted workbook size: {encryptedLength} bytes");

                // Verify that the workbook is indeed encrypted
                encryptedStream.Position = 0; // reset for reading
                LoadOptions loadOpts = new LoadOptions { Password = password };
                Workbook loadedEncrypted = new Workbook(encryptedStream, loadOpts);
                Console.WriteLine($"Loaded workbook IsEncrypted: {loadedEncrypted.Settings.IsEncrypted}");
            }

            // ------------------------------------------------------------
            // 4. Create an identical workbook without encryption for comparison
            // ------------------------------------------------------------
            Workbook plainWb = new Workbook();
            Worksheet plainSheet = plainWb.Worksheets[0];
            plainSheet.Cells["A1"].PutValue("Sample Text");
            plainSheet.Cells["B1"].PutValue(42);
            plainSheet.Cells["A2"].PutValue(DateTime.Now);
            // No password is set – the workbook stays unencrypted

            using (MemoryStream plainStream = new MemoryStream())
            {
                plainWb.Save(plainStream, SaveFormat.Xlsx);
                long plainLength = plainStream.Length;
                Console.WriteLine($"Unencrypted workbook size: {plainLength} bytes");
            }

            // ------------------------------------------------------------
            // 5. Show the overhead introduced by encryption
            // ------------------------------------------------------------
            // (The difference may vary depending on the content and format.)
        }
        catch (Exception ex)
        {
            Console.WriteLine($"An error occurred: {ex.Message}");
            Console.WriteLine(ex.StackTrace);
        }
    }
}
