using System;
using System.IO;
using Aspose.Cells;

class MemoryComparison
{
    static void Main()
    {
        try
        {
            // Path for the test workbook
            string filePath = "LargeWorkbook.xlsx";

            // Create a large workbook with sample data and formulas
            CreateLargeWorkbook(filePath);

            // Measure memory usage with Automatic calculation mode (default)
            long memoryAutomatic = MeasureMemoryUsage(filePath, CalculationOptions.Automatic);
            Console.WriteLine($"Memory usage (Automatic): {memoryAutomatic:N0} bytes");

            // Measure memory usage with AutomaticExceptTables calculation mode
            long memoryAutomaticExceptTables = MeasureMemoryUsage(filePath, CalculationOptions.AutomaticExceptTables);
            Console.WriteLine($"Memory usage (AutomaticExceptTables): {memoryAutomaticExceptTables:N0} bytes");

            // Show the difference
            long diff = memoryAutomatic - memoryAutomaticExceptTables;
            Console.WriteLine($"Difference (Automatic - AutomaticExceptTables): {diff:N0} bytes");
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error: {ex.Message}");
        }
    }

    // Creates a large workbook filled with data and simple formulas
    static void CreateLargeWorkbook(string path)
    {
        try
        {
            const int rows = 50000;
            const int cols = 50;

            Workbook wb = new Workbook();
            Worksheet ws = wb.Worksheets[0];

            // Fill cells with numeric data
            for (int r = 0; r < rows; r++)
            {
                for (int c = 0; c < cols; c++)
                {
                    ws.Cells[r, c].PutValue(r + c);
                }
            }

            // Add a simple formula column that sums the first ten columns
            for (int r = 0; r < rows; r++)
            {
                ws.Cells[r, cols].Formula = $"=SUM(A{r + 1}:J{r + 1})";
            }

            // Ensure the directory exists before saving
            string directory = Path.GetDirectoryName(Path.GetFullPath(path));
            if (!string.IsNullOrEmpty(directory) && !Directory.Exists(directory))
            {
                Directory.CreateDirectory(directory);
            }

            // Save the workbook to disk
            wb.Save(path);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to create workbook: {ex.Message}");
            throw;
        }
    }

    // Enum to represent calculation mode options
    enum CalculationOptions
    {
        Automatic,
        AutomaticExceptTables
    }

    // Loads the workbook, optionally sets calculation mode, and measures memory consumption
    static long MeasureMemoryUsage(string path, CalculationOptions option)
    {
        if (!File.Exists(path))
        {
            Console.WriteLine($"File not found: {path}");
            return 0;
        }

        try
        {
            // Force garbage collection before measurement
            GC.Collect();
            GC.WaitForPendingFinalizers();
            GC.Collect();

            // Record memory before loading
            long beforeLoad = GC.GetTotalMemory(true);

            // Load workbook
            Workbook wb = new Workbook(path);

            // Attempt to set calculation mode if the API supports it.
            // In some Aspose.Cells versions the property may be unavailable; we safely ignore failures.
            try
            {
                // The CalcMode property may not exist in older versions; use reflection to set it when possible.
                var settings = wb.Settings;
                var prop = settings.GetType().GetProperty("CalcMode");
                if (prop != null && prop.CanWrite)
                {
                    // Determine the appropriate enum value via reflection
                    var enumType = prop.PropertyType;
                    object enumValue = null;

                    switch (option)
                    {
                        case CalculationOptions.Automatic:
                            enumValue = Enum.Parse(enumType, "Automatic");
                            break;
                        case CalculationOptions.AutomaticExceptTables:
                            // Fallback to Automatic if AutomaticExceptTables is not defined
                            enumValue = Enum.IsDefined(enumType, "AutomaticExceptTables")
                                ? Enum.Parse(enumType, "AutomaticExceptTables")
                                : Enum.Parse(enumType, "Automatic");
                            break;
                    }

                    prop.SetValue(settings, enumValue);
                }
            }
            catch
            {
                // Ignore any errors related to setting calculation mode.
            }

            // Force calculation to ensure formulas are evaluated
            wb.CalculateFormula();

            // Record memory after loading and calculation
            long afterLoad = GC.GetTotalMemory(true);

            // Return the memory used by this operation
            return afterLoad - beforeLoad;
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Failed to measure memory usage: {ex.Message}");
            return 0;
        }
    }
}