using System;
using System.IO;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Validate input arguments
        if (args.Length == 0)
        {
            Console.WriteLine("Usage: Program <path-to-workbook>");
            return;
        }

        string filePath = args[0];

        if (!File.Exists(filePath))
        {
            Console.WriteLine($"Error: File not found -> {filePath}");
            return;
        }

        bool isEncrypted = false;
        Workbook workbook = null;

        // -----------------------------------------------------------------
        // 1. Try to load the workbook without providing a password.
        //    If the file is not encrypted this will succeed.
        // -----------------------------------------------------------------
        try
        {
            workbook = new Workbook(filePath);
            // Aspose.Cells exposes a boolean property IsEncrypted.
            // Use reflection in case the property name changes in future versions.
            var encryptedProp = typeof(Workbook).GetProperty("IsEncrypted");
            if (encryptedProp != null && encryptedProp.PropertyType == typeof(bool))
            {
                isEncrypted = (bool)encryptedProp.GetValue(workbook);
            }
        }
        catch (Exception ex)
        {
            // -----------------------------------------------------------------
            // 2. If loading fails, inspect the exception message to decide if
            //    the failure is due to encryption.
            // -----------------------------------------------------------------
            string msg = ex.Message ?? string.Empty;
            if (msg.IndexOf("password", StringComparison.OrdinalIgnoreCase) >= 0 ||
                msg.IndexOf("encrypted", StringComparison.OrdinalIgnoreCase) >= 0)
            {
                isEncrypted = true;

                // Attempt to load the workbook with an empty password just
                // to obtain the file format information.
                var loadOptions = new LoadOptions { Password = "" };
                try
                {
                    workbook = new Workbook(filePath, loadOptions);
                }
                catch (Exception inner)
                {
                    Console.WriteLine($"Unable to open encrypted workbook even with an empty password: {inner.Message}");
                    // At this point we know the file is encrypted, but we cannot read further.
                }
            }
            else
            {
                Console.WriteLine($"Failed to load workbook: {ex.Message}");
                return;
            }
        }

        // -----------------------------------------------------------------
        // 3. Determine the file format using the Workbook.FileFormat property.
        // -----------------------------------------------------------------
        string formatInfo = "Unknown";
        if (workbook != null)
        {
            formatInfo = workbook.FileFormat.ToString();
        }

        // -----------------------------------------------------------------
        // 4. Output the results.
        // -----------------------------------------------------------------
        Console.WriteLine($"File Path          : {filePath}");
        Console.WriteLine($"Detected Format    : {formatInfo}");
        Console.WriteLine($"Encryption Status : {(isEncrypted ? "Encrypted" : "Not Encrypted")}");
    }
}