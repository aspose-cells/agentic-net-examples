// Title: C# script to batch remove passwords from Excel workbooks in a folder and zip the original encrypted files using Aspose.Cells
// Common Searches: how to remove password protection from multiple Excel files using Aspose.Cells in C# | C# script to batch decrypt Excel workbooks and archive the original encrypted files | load an Excel workbook with a password and save it without protection using Aspose.Cells | create a zip archive of original encrypted Excel files after stripping passwords in .NET | process .xls .xlsx .xlsm .xlsb files to strip passwords with Aspose.Cells C#
// Tags: batch password removal Aspose.Cells | load workbook using LoadOptions password | save workbook without password Aspose.Cells | zip archive original encrypted Excel files C# | process multiple Excel extensions Aspose.Cells

using System;
using System.IO;
using System.IO.Compression;
using Aspose.Cells;

// The C# program validates a source directory, creates a zip archive named EncryptedArchive.zip, iterates over .xls, .xlsx, .xlsm, and .xlsb files, adds each original encrypted workbook to the archive, loads each workbook with a supplied password via LoadOptions, then saves it back in its original format without a password, handling errors and reporting progress.
class Program
{
    static void Main(string[] args)
    {
        try
        {
            if (args.Length < 1)
            {
                Console.WriteLine("Error: Source directory path is required.");
                Console.WriteLine("Usage: dotnet run <sourceDirectory> [password]");
                return;
            }

            string sourceDir = args[0];
            string password = args.Length >= 2 ? args[1] : string.Empty;

            if (!Directory.Exists(sourceDir))
            {
                Console.WriteLine($"Error: Directory \"{sourceDir}\" does not exist.");
                return;
            }

            // Archive file that will contain the original encrypted workbooks
            string archivePath = Path.Combine(sourceDir, "EncryptedArchive.zip");
            // Ensure any previous archive is removed so we start fresh
            if (File.Exists(archivePath))
            {
                File.Delete(archivePath);
            }

            // Create a zip archive for the original files
            using (FileStream zipToOpen = new FileStream(archivePath, FileMode.Create))
            using (ZipArchive archive = new ZipArchive(zipToOpen, ZipArchiveMode.Update))
            {
                // Process each Excel file in the directory (non‑recursive)
                string[] extensions = new[] { ".xls", ".xlsx", ".xlsm", ".xlsb" };
                foreach (string filePath in Directory.GetFiles(sourceDir))
                {
                    if (Array.IndexOf(extensions, Path.GetExtension(filePath).ToLowerInvariant()) < 0)
                        continue; // skip non‑Excel files

                    Console.WriteLine($"Processing \"{Path.GetFileName(filePath)}\"...");

                    // Verify the file exists before any operation
                    if (!File.Exists(filePath))
                    {
                        Console.WriteLine("  File not found – skipping.");
                        continue;
                    }

                    // Add the original (still encrypted) file to the archive before we modify it
                    try
                    {
                        archive.CreateEntryFromFile(filePath, Path.GetFileName(filePath), CompressionLevel.Optimal);
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"  Failed to add to archive: {ex.Message}");
                        continue;
                    }

                    // Load the workbook with the supplied password (if any)
                    LoadOptions loadOptions = new LoadOptions
                    {
                        Password = password
                    };

                    Workbook workbook;
                    try
                    {
                        workbook = new Workbook(filePath, loadOptions);
                    }
                    catch (CellsException cex)
                    {
                        // Aspose.Cells throws CellsException for incorrect password or other load issues
                        Console.WriteLine($"  Unable to load workbook: {cex.Message}");
                        continue;
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"  Unexpected error while loading: {ex.Message}");
                        continue;
                    }

                    // Save the workbook back without a password
                    try
                    {
                        SaveFormat format = GetSaveFormatFromExtension(Path.GetExtension(filePath));
                        workbook.Save(filePath, format);
                        Console.WriteLine("  Password removed and workbook saved.");
                    }
                    catch (Exception ex)
                    {
                        Console.WriteLine($"  Failed to save workbook: {ex.Message}");
                    }
                }
            }

            Console.WriteLine($"All done. Original encrypted files are stored in \"{archivePath}\".");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Fatal error: {ex.Message}");
        }
    }

    private static SaveFormat GetSaveFormatFromExtension(string ext)
    {
        switch (ext.ToLowerInvariant())
        {
            case ".xls":  return SaveFormat.Excel97To2003;
            case ".xlsx": return SaveFormat.Xlsx;
            case ".xlsm": return SaveFormat.Xlsm;
            case ".xlsb": return SaveFormat.Xlsb;
            default:      return SaveFormat.Xlsx; // fallback
        }
    }
}
