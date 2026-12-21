// Title: Load an Excel workbook from a ZIP archive using Aspose.Cells in C# by extracting the entry to a MemoryStream
// Common Searches: Aspose.Cells C# load workbook from zip entry without extracting to disk | How to read an .xlsx file stored inside a .zip archive using a memory stream in C# | Open a workbook from a zip archive with case‑insensitive entry name using Aspose.Cells | C# extract Excel file from zip and create Aspose.Cells Workbook object
// Tags: load workbook from zip memory stream Aspose.Cells | extract xlsx from zip archive C# | Aspose.Cells Workbook constructor with Stream | case‑insensitive zip entry lookup Aspose.Cells | save extracted workbook to file Aspose.Cells

using System;
using System.IO;
using System.IO.Compression;
using Aspose.Cells;

namespace AsposeCellsZipExample
{
    // The sample program takes a ZIP file path and an Excel entry name, finds the entry using a case‑insensitive match, copies the entry into a MemoryStream, and creates an Aspose.Cells Workbook from that stream. It then displays worksheet count, reads cell A1, and saves a copy of the workbook to the local file system.
    class Program
    {
        static void Main(string[] args)
        {
            // Validate arguments
            if (args.Length < 2)
            {
                Console.WriteLine("Usage: AsposeCellsZipExample <zipFilePath> <excelEntryName>");
                Console.WriteLine("Example: AsposeCellsZipExample \"C:\\Data\\workbooks.zip\" \"Sample.xlsx\"");
                return;
            }

            string zipFilePath = args[0];
            string excelEntryName = args[1];

            if (!File.Exists(zipFilePath))
            {
                Console.WriteLine($"Error: ZIP file not found at '{zipFilePath}'.");
                return;
            }

            try
            {
                // Open the ZIP archive for reading
                using (FileStream zipStream = new FileStream(zipFilePath, FileMode.Open, FileAccess.Read))
                using (ZipArchive archive = new ZipArchive(zipStream, ZipArchiveMode.Read, leaveOpen: false))
                {
                    // Locate the requested entry (case‑insensitive search)
                    ZipArchiveEntry excelEntry = null;
                    foreach (var entry in archive.Entries)
                    {
                        if (string.Equals(entry.FullName, excelEntryName, StringComparison.OrdinalIgnoreCase))
                        {
                            excelEntry = entry;
                            break;
                        }
                    }

                    if (excelEntry == null)
                    {
                        Console.WriteLine($"Error: Entry '{excelEntryName}' not found in the ZIP archive.");
                        return;
                    }

                    // Extract the entry into a memory stream
                    using (Stream entryStream = excelEntry.Open())
                    using (MemoryStream workbookStream = new MemoryStream())
                    {
                        entryStream.CopyTo(workbookStream);
                        workbookStream.Position = 0; // Reset position before passing to Workbook

                        // Load the workbook from the memory stream
                        Workbook workbook = new Workbook(workbookStream);
                        
                        // Demonstrate that the workbook is loaded by printing basic info
                        Console.WriteLine($"Workbook loaded successfully from ZIP entry '{excelEntryName}'.");
                        Console.WriteLine($"Number of worksheets: {workbook.Worksheets.Count}");

                        // Optionally, read the value of cell A1 from the first worksheet
                        if (workbook.Worksheets.Count > 0)
                        {
                            Worksheet sheet = workbook.Worksheets[0];
                            var cellValue = sheet.Cells["A1"].Value;
                            Console.WriteLine($"First worksheet name: {sheet.Name}");
                            Console.WriteLine($"Cell A1 value: {(cellValue ?? "null")}");
                        }

                        // Save a copy to the local file system to verify the load succeeded
                        string outputPath = Path.Combine(
                            Path.GetDirectoryName(zipFilePath) ?? Environment.CurrentDirectory,
                            $"Extracted_{Path.GetFileNameWithoutExtension(excelEntryName)}_Copy.xlsx");

                        workbook.Save(outputPath, SaveFormat.Xlsx);
                        Console.WriteLine($"Workbook saved to '{outputPath}'.");
                    }
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An unexpected error occurred:");
                Console.WriteLine(ex.Message);
                Console.WriteLine(ex.StackTrace);
            }
        }
    }
}
