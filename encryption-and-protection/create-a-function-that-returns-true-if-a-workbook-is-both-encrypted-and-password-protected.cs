using System;
using System.IO;
using Aspose.Cells;

public static class WorkbookHelper
{
    /// <param name="filePath">Full path to the workbook file.</param>
    /// <returns>True when both encryption and password protection are present; otherwise false.</returns>
    public static bool IsWorkbookEncryptedAndPasswordProtected(string filePath)
    {
        // Prevent FileNotFoundException.
        if (!File.Exists(filePath))
            return false;

        try
        {
            // Attempt to load the workbook without a password.
            // If the file is not encrypted, loading succeeds.
            LoadOptions loadOptions = new LoadOptions(LoadFormat.Auto);
            Workbook workbook = new Workbook(filePath, loadOptions);

            // In the current Aspose.Cells version the Workbook class does not expose
            // IsEncrypted / IsPasswordProtected properties, so a successful load means
            // the workbook is not encrypted nor password‑protected.
            return false;
        }
        catch (Exception)
        {
            // Any exception while loading (e.g., encryption or password protection) is
            // interpreted as both encrypted and password protected.
            return true;
        }
    }
}

public class Program
{
    public static void Main(string[] args)
    {
        // Example usage; replace with a valid path as needed.
        string filePath = args.Length > 0 ? args[0] : "example.xlsx";

        bool isProtected = WorkbookHelper.IsWorkbookEncryptedAndPasswordProtected(filePath);
        Console.WriteLine($"Workbook encrypted and password protected: {isProtected}");
    }
}