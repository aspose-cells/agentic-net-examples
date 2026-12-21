using System;
using System.Linq;

namespace Aspose.Cells
{
    // Minimal definition of ICustomFunction for compatibility with older Aspose.Cells versions.
    public interface ICustomFunction
    {
        /// <param name="args">Array of arguments passed to the function.</param>
        /// <param name="result">The result of the function calculation.</param>
        /// <returns>True if the calculation succeeded; otherwise, false.</returns>
        bool Evaluate(object[] args, out object result);
    }

    /// <summary>
    /// Example implementation of a custom function that sums numeric arguments.
    /// </summary>
    public class MyCustomFunction : ICustomFunction
    {
        /// <param name="args">Array of arguments passed to the function.</param>
        /// <param name="result">The result of the function calculation.</param>
        /// <returns>True if the calculation succeeded; otherwise, false.</returns>
        public bool Evaluate(object[] args, out object result)
        {
            result = null!;
            double sum = 0.0;

            try
            {
                foreach (object arg in args)
                {
                    if (arg == null)
                        continue; // Treat null as zero.

                    // Direct numeric types.
                    switch (arg)
                    {
                        case double d:
                            sum += d;
                            continue;
                        case int i:
                            sum += i;
                            continue;
                        case float f:
                            sum += f;
                            continue;
                        case decimal dec:
                            sum += (double)dec;
                            continue;
                    }

                    // Attempt to parse from string representation.
                    if (double.TryParse(arg.ToString(), out double parsed))
                    {
                        sum += parsed;
                    }
                    else
                    {
                        // Non‑numeric argument encountered.
                        return false;
                    }
                }

                result = sum;
                return true;
            }
            catch
            {
                // In case of unexpected errors, indicate failure.
                result = null!;
                return false;
            }
        }
    }

    // Entry point for the console application.
    public static class Program
    {
        public static void Main(string[] args)
        {
            try
            {
                // Sample arguments to sum.
                object[] functionArgs = new object[] { 10, 20.5, "30", null, 5.5f, 2m };

                MyCustomFunction customFunc = new MyCustomFunction();

                if (customFunc.Evaluate(functionArgs, out object result))
                {
                    Console.WriteLine($"Sum = {result}");
                }
                else
                {
                    Console.WriteLine("Custom function evaluation failed.");
                }
            }
            catch (Exception ex)
            {
                // Catch any unexpected exceptions to prevent the program from crashing.
                Console.WriteLine($"An error occurred: {ex.Message}");
            }
        }
    }
}