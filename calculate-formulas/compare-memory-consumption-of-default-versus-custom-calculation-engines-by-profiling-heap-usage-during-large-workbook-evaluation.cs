using System;
using System.Diagnostics;
using System.IO;
using Aspose.Cells;

class SimpleSumEngine : AbstractCalculationEngine
{
    public override void Calculate(CalculationData data)
    {
        // Handle only the SUM function; other functions fall back to first parameter
        if (string.Equals(data.FunctionName, "SUM", StringComparison.OrdinalIgnoreCase))
        {
            double sum = 0;
            for (int i = 0; i < data.ParamCount; i++)
            {
                object val = data.GetParamValue(i);
                switch (val)
                {
                    case double d:
                        sum += d;
                        break;
                    case int iVal:
                        sum += iVal;
                        break;
                    case string s when double.TryParse(s, out double ds):
                        sum += ds;
                        break;
                    case null:
                        break;
                    default:
                        // Attempt to convert other numeric types
                        try
                        {
                            sum += Convert.ToDouble(val);
                        }
                        catch
                        {
                            // ignore non‑numeric values
                        }
                        break;
                }
            }
            data.CalculatedValue = sum;
        }
        else
        {
            // Simple fallback: return the first parameter as the result
            data.CalculatedValue = data.ParamCount > 0 ? data.GetParamValue(0) : null;
        }
    }
}

class Program
{
    // Helper to get a clean memory snapshot (GC + total managed memory)
    static long GetManagedMemory()
    {
        GC.Collect();
        GC.WaitForPendingFinalizers();
        GC.Collect();
        return GC.GetTotalMemory(true);
    }

    // Helper to get process private memory (includes unmanaged allocations)
    static long GetProcessPrivateMemory()
    {
        return Process.GetCurrentProcess().PrivateMemorySize64;
    }

    static void Main()
    {
        const int rowCount = 20000;   // large number of rows to stress the engine
        const int colCount = 4;       // columns A‑D contain data, E contains formula

        // --------------------------------------------------------------------
        // 1. Build a workbook with data and SUM formulas
        // --------------------------------------------------------------------
        Workbook sourceWorkbook = new Workbook();
        Worksheet sheet = sourceWorkbook.Worksheets[0];
        Random rnd = new Random();

        for (int row = 0; row < rowCount; row++)
        {
            // Fill columns A‑D with random numbers
            for (int col = 0; col < colCount; col++)
            {
                sheet.Cells[row, col].PutValue(rnd.NextDouble() * 1000);
            }

            // Column E: SUM of A‑D for the same row
            string formula = $"=SUM(A{row + 1}:D{row + 1})";
            sheet.Cells[row, colCount].Formula = formula;
        }

        // --------------------------------------------------------------------
        // 2. Clone the source workbook for each test scenario
        // --------------------------------------------------------------------
        Workbook wbDefault = new Workbook();
        wbDefault.Copy(sourceWorkbook);

        Workbook wbCustom = new Workbook();
        wbCustom.Copy(sourceWorkbook);

        // --------------------------------------------------------------------
        // 3. Measure memory before any calculations
        // --------------------------------------------------------------------
        long memBefore = GetManagedMemory();
        long procMemBefore = GetProcessPrivateMemory();

        Console.WriteLine("=== Memory Snapshot Before Calculations ===");
        Console.WriteLine($"Managed (GC)   : {memBefore:N0} bytes");
        Console.WriteLine($"Process Private: {procMemBefore:N0} bytes");
        Console.WriteLine();

        // --------------------------------------------------------------------
        // 4. Default calculation engine
        // --------------------------------------------------------------------
        long memBeforeDefault = GetManagedMemory();
        try
        {
            wbDefault.CalculateFormula(); // uses Aspose.Cells built‑in engine
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error during default calculation: {ex.Message}");
        }
        long memAfterDefault = GetManagedMemory();

        Console.WriteLine("=== Default Calculation Engine ===");
        Console.WriteLine($"Managed memory before : {memBeforeDefault:N0} bytes");
        Console.WriteLine($"Managed memory after  : {memAfterDefault:N0} bytes");
        Console.WriteLine($"Δ Managed             : {memAfterDefault - memBeforeDefault:N0} bytes");
        Console.WriteLine();

        // --------------------------------------------------------------------
        // 5. Custom calculation engine (SimpleSumEngine)
        // --------------------------------------------------------------------
        CalculationOptions customOptions = new CalculationOptions
        {
            CustomEngine = new SimpleSumEngine()
        };

        long memBeforeCustom = GetManagedMemory();
        try
        {
            wbCustom.CalculateFormula(customOptions);
        }
        catch (Exception ex)
        {
            Console.WriteLine($"Error during custom calculation: {ex.Message}");
        }
        long memAfterCustom = GetManagedMemory();

        Console.WriteLine("=== Custom Calculation Engine (SimpleSumEngine) ===");
        Console.WriteLine($"Managed memory before : {memBeforeCustom:N0} bytes");
        Console.WriteLine($"Managed memory after  : {memAfterCustom:N0} bytes");
        Console.WriteLine($"Δ Managed             : {memAfterCustom - memBeforeCustom:N0} bytes");
        Console.WriteLine();

        // --------------------------------------------------------------------
        // 6. Final process memory snapshot
        // --------------------------------------------------------------------
        long procMemAfter = GetProcessPrivateMemory();
        Console.WriteLine("=== Process Private Memory ===");
        Console.WriteLine($"Before any calculation : {procMemBefore:N0} bytes");
        Console.WriteLine($"After both calculations : {procMemAfter:N0} bytes");
        Console.WriteLine($"Δ Process Private       : {procMemAfter - procMemBefore:N0} bytes");
        Console.WriteLine();

        // --------------------------------------------------------------------
        // 7. Simple verification that formulas were evaluated
        // --------------------------------------------------------------------
        Console.WriteLine("Sample results (row 1):");
        Console.WriteLine($"Default engine  - Cell E1: {wbDefault.Worksheets[0].Cells[0, colCount].StringValue}");
        Console.WriteLine($"Custom engine   - Cell E1: {wbCustom.Worksheets[0].Cells[0, colCount].StringValue}");
    }
}