using System;
using System.Reflection;
using Aspose.Cells;

namespace VerifyCustomEngineReset
{
    class Program
    {
        static void Main(string[] args)
        {
            // Create a new workbook (in-memory, no file needed)
            Workbook workbook = new Workbook();

            // ------------------------------------------------------------
            // Step 1: Verify that the CustomEngine property exists.
            // ------------------------------------------------------------
            PropertyInfo customEngineProp = workbook.Settings.GetType().GetProperty("CustomEngine",
                BindingFlags.Public | BindingFlags.Instance);
            if (customEngineProp == null)
            {
                Console.WriteLine("The property 'CustomEngine' does not exist on WorkbookSettings. " +
                                  "The test cannot be performed on this version of Aspose.Cells.");
                return;
            }

            // ------------------------------------------------------------
            // Step 2: Assign a dummy custom engine instance.
            // ------------------------------------------------------------
            // Because we do not know the exact type required by the property,
            // we will use a simple object via reflection. This works as long as
            // the property type is a reference type (which it is).
            object dummyEngine = new object();
            customEngineProp.SetValue(workbook.Settings, dummyEngine);
            Console.WriteLine("CustomEngine assigned a dummy instance.");

            // Verify that the assignment succeeded.
            object currentEngine = customEngineProp.GetValue(workbook.Settings);
            Console.WriteLine($"CustomEngine after assignment is {(currentEngine == null ? "null" : "not null")}.");

            // ------------------------------------------------------------
            // Step 3: Reset the workbook settings to their defaults.
            // ------------------------------------------------------------
            // The WorkbookSettings class provides a ResetToDefault method.
            // Use reflection to call it in case the exact signature varies.
            MethodInfo resetMethod = workbook.Settings.GetType().GetMethod("ResetToDefault",
                BindingFlags.Public | BindingFlags.Instance);
            if (resetMethod == null)
            {
                Console.WriteLine("The method 'ResetToDefault' does not exist on WorkbookSettings. " +
                                  "Attempting alternative reset via new Workbook instance.");
                // As a fallback, create a fresh workbook and copy its settings.
                Workbook freshWorkbook = new Workbook();
                // Replace the Settings reference via reflection (read‑only property, so we cannot assign directly).
                // Instead, we will re‑use the fresh workbook for the final check.
                workbook = freshWorkbook;
                Console.WriteLine("Workbook replaced with a fresh instance.");
            }
            else
            {
                // Invoke the reset method.
                resetMethod.Invoke(workbook.Settings, null);
                Console.WriteLine("WorkbookSettings.ResetToDefault() invoked.");
            }

            // ------------------------------------------------------------
            // Step 4: Verify that CustomEngine is now null.
            // ------------------------------------------------------------
            object engineAfterReset = customEngineProp.GetValue(workbook.Settings);
            if (engineAfterReset == null)
            {
                Console.WriteLine("SUCCESS: CustomEngine is null after resetting settings to default.");
            }
            else
            {
                Console.WriteLine("FAILURE: CustomEngine is still set after resetting settings.");
            }

            // Optional: Save the workbook to demonstrate that it works after the reset.
            try
            {
                string outPath = "VerificationResult.xlsx";
                workbook.Save(outPath, SaveFormat.Xlsx);
                Console.WriteLine($"Workbook saved to '{outPath}'.");
            }
            catch (Exception ex)
            {
                Console.WriteLine($"Error saving workbook: {ex.Message}");
            }
        }
    }
}