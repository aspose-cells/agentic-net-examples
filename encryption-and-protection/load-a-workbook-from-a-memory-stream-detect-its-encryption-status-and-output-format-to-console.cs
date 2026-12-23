// Title: Detect if an Excel workbook in a MemoryStream is password‑protected and read its format with Aspose.Cells for .NET
// Common Searches: how to check if a workbook loaded from a MemoryStream is encrypted using Aspose.Cells C# | Aspose.Cells detect password protection when opening an Excel file from a stream without a password | retrieve file format of an Excel workbook after loading it from a MemoryStream with Aspose.Cells | load encrypted Excel workbook from a MemoryStream using LoadOptions password property in C# | catch CellsException to determine encryption status of an Excel file with Aspose.Cells
// Tags: Aspose.Cells detect encrypted workbook from stream | LoadOptions password property Aspose.Cells | Workbook FileFormat retrieval Aspose.Cells | MemoryStream workbook loading Aspose.Cells | handling password‑protected Excel files Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example creates a sample workbook (optionally password‑protected), saves it to a MemoryStream, then attempts to load it without a password. By catching a CellsException that mentions "password", it determines whether the workbook is encrypted. It prints the encryption flag and, if the workbook is not encrypted, outputs the Workbook.FileFormat value. When encrypted, it shows how to reload the workbook with the correct password and display its format.
class Program
{
    static void Main()
    {
        // -----------------------------------------------------------------
        // 1. Create a sample workbook in memory.
        //    The workbook is saved to a MemoryStream and optionally
        //    encrypted with a password.
        // -----------------------------------------------------------------
        const string password = "SecretPassword";
        MemoryStream workbookStream = CreateSampleWorkbook(encrypt: true, password: password);

        // -----------------------------------------------------------------
        // 2. Attempt to load the workbook from the memory stream **without**
        //    providing a password. If the workbook is encrypted an exception
        //    will be thrown.
        // -----------------------------------------------------------------
        bool isEncrypted = false;
        Workbook loadedWorkbook = null;

        // Reset the stream position before each load attempt.
        workbookStream.Position = 0;

        try
        {
            // LoadOptions without a password.
            LoadOptions loadOptions = new LoadOptions(LoadFormat.Xlsx);
            loadedWorkbook = new Workbook(workbookStream, loadOptions);
        }
        catch (CellsException ex)
        {
            // Aspose.Cells throws CellsException when a password is required.
            // The exact error code/message may vary between versions, so we
            // treat any CellsException that mentions "password" as an encryption
            // indicator.
            if (ex.Message.IndexOf("password", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                isEncrypted = true;
            }
            else
            {
                // Unexpected CellsException – rethrow after logging.
                Console.WriteLine($"Unexpected CellsException: {ex.Message}");
                return;
            }
        }
        catch (Exception ex)
        {
            // Any other exception is unexpected.
            Console.WriteLine($"Unexpected error: {ex.Message}");
            return;
        }

        // -----------------------------------------------------------------
        // 3. Output the detection results.
        // -----------------------------------------------------------------
        Console.WriteLine($"Workbook is encrypted: {isEncrypted}");

        if (!isEncrypted && loadedWorkbook != null)
        {
            // The FileFormat property returns a FileFormatType enum value.
            Console.WriteLine($"Workbook format: {loadedWorkbook.FileFormat}");
        }
        else if (isEncrypted)
        {
            // Demonstrate how to load the encrypted workbook correctly.
            try
            {
                workbookStream.Position = 0;
                LoadOptions securedLoad = new LoadOptions(LoadFormat.Xlsx) { Password = password };
                Workbook decryptedWorkbook = new Workbook(workbookStream, securedLoad);
                Console.WriteLine($"Successfully loaded encrypted workbook. Format: {decryptedWorkbook.FileFormat}");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Failed to load encrypted workbook with password: {ex.Message}");
            }
        }
    }

    /// <param name="encrypt">If true, the workbook will be password‑protected.</param>
    /// <param name="password">Password to apply when <paramref name="encrypt"/> is true.</param>
    /// <returns>A MemoryStream containing the workbook data.</returns>
    private static MemoryStream CreateSampleWorkbook(bool encrypt, string password)
    {
        // Create a new workbook and put a sample value.
        Workbook wb = new Workbook();
        Worksheet ws = wb.Worksheets[0];
        ws.Cells["A1"].PutValue("Sample data");

        // Apply password protection if requested.
        if (encrypt)
        {
            wb.Settings.Password = password;
        }

        // Save the workbook to a memory stream.
        MemoryStream ms = new MemoryStream();
        wb.Save(ms, SaveFormat.Xlsx);
        ms.Position = 0; // Reset for reading.
        return ms;
    }
}
