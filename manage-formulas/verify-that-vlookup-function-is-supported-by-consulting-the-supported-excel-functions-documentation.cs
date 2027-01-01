// Title: Check if the VLOOKUP function is supported in Aspose.Cells for .NET using reflection
// Common Searches: how to programmatically verify VLOOKUP availability in Aspose.Cells C# | using reflection to call IsFunctionSupported for Excel functions in Aspose.Cells | determine supported Excel formulas at runtime with Aspose.Cells .NET API | fallback to Aspose.Cells Formula.IsFunctionSupported when instance method is missing | check Excel function support in an Aspose.Cells workbook using C#
// Tags: Aspose.Cells IsFunctionSupported via reflection | C# detect supported Excel functions Aspose.Cells | static Formula.IsFunctionSupported fallback | verify VLOOKUP support Aspose.Cells | runtime Excel formula availability .NET

using System;
using System.Reflection;
using Aspose.Cells;

namespace VLookupSupportCheck
{
    // The example creates an empty Workbook and uses reflection to invoke either an instance IsFunctionSupported method or the static Formula.IsFunctionSupported method, allowing you to determine at runtime whether the VLOOKUP function is supported by the current Aspose.Cells version.
    class Program
    {
        static void Main(string[] args)
        {
            try
            {
                // Initialize Aspose.Cells engine with an empty workbook
                Workbook workbook = new Workbook();

                bool isSupported = false;

                // Try the direct API first (available in newer versions)
                try
                {
                    // Some versions expose IsFunctionSupported as an instance method
                    MethodInfo directMethod = workbook.GetType().GetMethod("IsFunctionSupported", new[] { typeof(string) });
                    if (directMethod != null)
                    {
                        isSupported = (bool)directMethod.Invoke(workbook, new object[] { "VLOOKUP" });
                    }
                }
                catch
                {
                    // Ignore and fall back to reflection on the static Formula class
                }

                // Fallback to the static Formula.IsFunctionSupported method via reflection
                if (!isSupported)
                {
                    Type formulaType = Type.GetType("Aspose.Cells.Formula, Aspose.Cells");
                    if (formulaType != null)
                    {
                        MethodInfo staticMethod = formulaType.GetMethod("IsFunctionSupported", BindingFlags.Public | BindingFlags.Static, null, new[] { typeof(string) }, null);
                        if (staticMethod != null)
                        {
                            isSupported = (bool)staticMethod.Invoke(null, new object[] { "VLOOKUP" });
                        }
                    }
                }

                Console.WriteLine($"VLOOKUP function supported: {isSupported}");
            }
            catch (Exception ex)
            {
                Console.WriteLine("An error occurred while checking VLOOKUP support:");
                Console.WriteLine(ex.ToString());
            }
        }
    }
}
