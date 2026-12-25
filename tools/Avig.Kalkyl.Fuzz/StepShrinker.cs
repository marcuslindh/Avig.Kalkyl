using System.Text.RegularExpressions;

namespace Avig.Kalkyl.Fuzz;

/// <summary>Takes away from a recipe every step its finding does not need.</summary>
internal static class StepShrinker
{
    /// <summary>The shortest recipe found that still gives the same kind of failure; the input itself when it gives none.</summary>
    /// <param name="run">The harness.</param>
    /// <param name="input">The recipe.</param>
    /// <param name="header">How many bytes come before the first step.</param>
    /// <param name="stepLength">How many bytes a step is.</param>
    public static async Task<byte[]> ShrinkAsync(Func<byte[], Task> run, byte[] input, int header, int stepLength)
    {
        string wanted = await FailureOfAsync(run, input);
        bool shorter = wanted.Length > 0;

        while (shorter == true)
        {
            shorter = false;

            for (int step = ((input.Length - header) / stepLength) - 1; step >= 0; step--)
            {
                byte[] without = [.. input.Take(header + (step * stepLength)), .. input.Skip(header + ((step + 1) * stepLength))];

                if (await FailureOfAsync(run, without) == wanted)
                {
                    input = without;
                    shorter = true;
                }
            }
        }

        return input;
    }

    private static async Task<string> FailureOfAsync(Func<byte[], Task> run, byte[] input)
    {
        try
        {
            await run(input);

            return string.Empty;
        }
        catch (Exception exception)
        {
            string message = Regex.Replace(exception.Message, "[0-9]+", "0");

            return exception.GetType().Name + message[..Math.Min(message.Length, 30)];
        }
    }
}
