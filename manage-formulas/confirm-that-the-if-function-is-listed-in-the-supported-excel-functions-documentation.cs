// Title: Programmatically verify IF Excel function support in Aspose.Cells for .NET using Formula.IsFunctionSupported with a fallback formula test
// Common Searches: how to check if the IF function is supported by Aspose.Cells in C# | using Formula.IsFunctionSupported to detect unsupported Excel functions in .NET | fallback method to test Excel function availability in Aspose.Cells | verify VLOOKUP support in Aspose.Cells programmatically | determine supported Excel functions with Aspose.Cells API
// Tags: Aspose.Cells Formula.IsFunctionSupported usage | C# fallback formula evaluation for function support | detect unsupported Excel functions in Aspose.Cells | programmatic verification of IF function in .NET | Excel function compatibility check with Aspose.Cells

using System;
using Aspose.Cells;
using System.Reflection;

namespace AsposeCellsFunctionCheck
{
    // The example shows how to programmatically determine whether the IF (and other) Excel functions are supported by Aspose.Cells for .NET by first calling the static Formula.IsFunctionSupported method via reflection and, if unavailable, inserting a minimal formula and invoking CalculateFormula as a fallback.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Check support for the IF function
                bool isIfSupported = IsFunctionSupported("IF");
                Console.WriteLine($"IF function supported in Aspose.Cells: {isIfSupported}");

                // Additional verification for a few common functions
                string[] functionsToCheck = { "SUM", "VLOOKUP", "INDEX", "MATCH", "IFERROR" };
                foreach (string func in functionsToCheck)
                {
                    bool supported = IsFunctionSupported(func);
                    Console.WriteLine($"{func} supported: {supported}");
                }
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while checking function support:");
                Console.WriteLine(ex.Message);
            }
        }

        private static bool IsFunctionSupported(string functionName)
        {
            try
            {
                // Attempt to call Formula.IsFunctionSupported via reflection (covers newer library versions)
                Type formulaType = Type.GetType("Aspose.Cells.Formula, Aspose.Cells");
                if (formulaType != null)
                {
                    MethodInfo isSupportedMethod = formulaType.GetMethod(
                        "IsFunctionSupported",
                        BindingFlags.Public | BindingFlags.Static,
                        null,
                        new[] { typeof(string) },
                        null);

                    if (isSupportedMethod != null)
                    {
                        return (bool)isSupportedMethod.Invoke(null, new object[] { functionName });
                    }
                }
            }
            catch
            {
                // Ignore reflection errors and proceed to fallback test
            }

            // Fallback: try to set a simple formula using the function and calculate it
            try
            {
                Workbook wb = new Workbook();
                Cell cell = wb.Worksheets[0].Cells["A1"];

                // Build a minimal formula; special case IF which requires three arguments
                string formula = functionName.Equals("IF", StringComparison.OrdinalIgnoreCase)
                    ? "=IF(1=1,1,0)"
                    : $"={functionName}(1)";

                cell.Formula = formula;
                wb.CalculateFormula(); // If the function is unsupported, an exception is thrown
                return true;
            }
            catch
            {
                return false;
            }
        }
    }
}
