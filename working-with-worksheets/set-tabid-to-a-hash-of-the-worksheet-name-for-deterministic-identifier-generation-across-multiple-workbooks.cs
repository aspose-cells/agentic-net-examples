using System;
using System.IO;
using System.Security.Cryptography;
using System.Text;
using Aspose.Cells;

class Program
{
    static void Main(string[] args)
    {
        // Optional: set your Aspose.Cells license here
        // var license = new License();
        // license.SetLicense("Aspose.Cells.lic");

        // Determine the folder containing workbooks
        string folderPath = args.Length > 0 ? args[0] : Directory.GetCurrentDirectory();

        if (!Directory.Exists(folderPath))
        {
            Console.Error.WriteLine($"Error: Folder does not exist -> {folderPath}");
            return;
        }

        // Find all .xlsx files in the folder (you can add other extensions if needed)
        string[] workbookFiles = Directory.GetFiles(folderPath, "*.xlsx", SearchOption.TopDirectoryOnly);

        if (workbookFiles.Length == 0)
        {
            Console.WriteLine($"No .xlsx files found in folder: {folderPath}");
            return;
        }

        foreach (string filePath in workbookFiles)
        {
            try
            {
                Console.WriteLine($"Processing workbook: {Path.GetFileName(filePath)}");

                // Load the workbook
                Workbook workbook = new Workbook(filePath);

                // Iterate through each worksheet and set TabId based on a deterministic hash of its name
                foreach (Worksheet sheet in workbook.Worksheets)
                {
                    int deterministicId = ComputeDeterministicHash(sheet.Name);
                    sheet.TabId = deterministicId;
                    Console.WriteLine($"  Worksheet \"{sheet.Name}\" => TabId set to {deterministicId}");
                }

                // Save the modified workbook to a new file to preserve the original
                string outputFile = Path.Combine(
                    folderPath,
                    Path.GetFileNameWithoutExtension(filePath) + "_TabId.xlsx");

                workbook.Save(outputFile, SaveFormat.Xlsx);
                Console.WriteLine($"Saved updated workbook as: {Path.GetFileName(outputFile)}");
            }
            catch (Exception ex)
            {
                Console.Error.WriteLine($"Failed to process \"{Path.GetFileName(filePath)}\": {ex.Message}");
            }
        }
    }

    /// <summary>
    /// Generates a deterministic 32‑bit integer hash from a string.
    /// Uses SHA‑256 and takes the first four bytes (little‑endian) as the int value.
    /// This ensures the same worksheet name always yields the same TabId across workbooks.
    /// </summary>
    private static int ComputeDeterministicHash(string input)
    {
        using (SHA256 sha256 = SHA256.Create())
        {
            byte[] data = Encoding.UTF8.GetBytes(input);
            byte[] hash = sha256.ComputeHash(data);
            // Convert first 4 bytes of the hash to an Int32 (little‑endian)
            return BitConverter.ToInt32(hash, 0);
        }
    }
}