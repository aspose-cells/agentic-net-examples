// Title: How to load an Excel workbook from a file and access the first worksheet using Aspose.Cells in C#
// Common Searches: C# Aspose.Cells load workbook from file path and get first worksheet | Read cell A1 after opening an Excel file with Aspose.Cells .NET | Create a sample Excel workbook when file is missing and open it using Aspose.Cells | Retrieve worksheet at index 0 with Aspose.Cells library in C# | Handle file‑not‑found error while loading a workbook with Aspose.Cells
// Tags: load workbook from file Aspose.Cells C# | access first worksheet by index Aspose.Cells | read cell A1 value Aspose.Cells | create sample workbook if missing Aspose.Cells | exception handling workbook loading Aspose.Cells

using System;
using System.IO;
using Aspose.Cells;

// The example determines a workbook path (command‑line argument or default Sample.xlsx), creates a minimal workbook with a value in A1 if the file does not exist, loads the workbook using Aspose.Cells, retrieves the first worksheet (index 0), prints its name, reads the A1 cell value, and includes robust exception handling.
class Program
{
    static void Main(string[] args)
    {
        // Determine the workbook file path.
        // If a path is supplied as a command‑line argument it is used,
        // otherwise a file named "Sample.xlsx" in the current directory is used.
        string filePath = args.Length > 0
            ? args[0]
            : Path.Combine(Directory.GetCurrentDirectory(), "Sample.xlsx");

        try
        {
            // Ensure the file exists. If it does not, create a simple workbook so the demo can run.
            if (!File.Exists(filePath))
            {
                Console.WriteLine($"File not found: {filePath}");
                Console.WriteLine("Creating a sample workbook...");
                CreateSampleWorkbook(filePath);
                Console.WriteLine($"Sample workbook created at: {filePath}");
            }

            // Load the workbook from the specified file.
            Workbook workbook = new Workbook(filePath);

            // Access the first worksheet (index 0).
            Worksheet firstWorksheet = workbook.Worksheets[0];

            // Output some basic information.
            Console.WriteLine($"Workbook loaded successfully from: {filePath}");
            Console.WriteLine($"First worksheet name: {firstWorksheet.Name}");

            // Demonstrate reading a cell value (A1) if it exists.
            Cell cellA1 = firstWorksheet.Cells["A1"];
            Console.WriteLine($"Cell A1 value: {(cellA1.Value ?? "null")}");
        }
        catch (Exception ex)
        {
            // Report any errors that occur during loading or processing.
            Console.WriteLine($"An error occurred: {ex.Message}");
        }
    }

    // Helper method to create a minimal workbook with a single sheet and a value in A1.
    private static void CreateSampleWorkbook(string path)
    {
        Workbook wb = new Workbook();                     // Uses the default constructor (XLSX format)
        Worksheet ws = wb.Worksheets[0];
        ws.Name = "DemoSheet";
        ws.Cells["A1"].PutValue("Hello Aspose.Cells!");
        wb.Save(path, SaveFormat.Xlsx);
    }
}
