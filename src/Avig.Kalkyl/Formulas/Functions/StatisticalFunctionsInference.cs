using Special = Avig.Kalkyl.Formulas.Functions.StatisticalFunctionsSpecial;

namespace Avig.Kalkyl.Formulas.Functions;

/// <summary>
/// The inverses that are solved numerically (BETA.INV, GAMMA.INV, F.INV.RT, BINOM.INV), the
/// hypergeometric and negative binomial distributions, and the tests (T.TEST, F.TEST, CHISQ.TEST,
/// Z.TEST), each also under the name Excel 2007 and earlier gave it.
/// </summary>
internal static class StatisticalFunctionsInference
{
    /// <summary>Terms below this share of the sum so far end a series that only gets smaller.</summary>
    private const double Negligible = 1e-17;

    public static void Register(FunctionTable table)
    {
        table.Add("BETA.INV", 3, 5, BetaInverse);
        table.Add("BETAINV", 3, 5, BetaInverse);
        table.Add("GAMMA.INV", 3, 3, GammaInverse);
        table.Add("GAMMAINV", 3, 3, GammaInverse);
        table.Add("F.INV.RT", 3, 3, FInverseRightTail);
        table.Add("FINV", 3, 3, FInverseRightTail);
        table.Add("BINOM.INV", 3, 3, BinomialInverse);
        table.Add("CRITBINOM", 3, 3, BinomialInverse);
        table.Add("HYPGEOM.DIST", 5, 5, call => Hypergeometric(call, false));
        table.Add("HYPGEOMDIST", 4, 4, call => Hypergeometric(call, true));
        table.Add("NEGBINOM.DIST", 4, 4, call => NegativeBinomial(call, false));
        table.Add("NEGBINOMDIST", 3, 3, call => NegativeBinomial(call, true));
        table.Add("T.TEST", 4, 4, TTest);
        table.Add("TTEST", 4, 4, TTest);
        table.Add("F.TEST", 2, 2, FTest);
        table.Add("FTEST", 2, 2, FTest);
        table.Add("CHISQ.TEST", 2, 2, ChiSquareTest);
        table.Add("CHITEST", 2, 2, ChiSquareTest);
        table.Add("Z.TEST", 2, 3, ZTest);
        table.Add("ZTEST", 2, 3, ZTest);
    }

    /// <summary>BETA.INV(p, alpha, beta, [A], [B]): the x in [A, B] where the cumulative beta distribution is p.</summary>
    private static Value BetaInverse(FunctionCall call)
    {
        if (call.TryNumber(0, out double probability, out Value error) == false
            || call.TryNumber(1, out double alpha, out error) == false
            || call.TryNumber(2, out double beta, out error) == false
            || call.TryNumber(3, 0, out double lower, out error) == false
            || call.TryNumber(4, 1, out double upper, out error) == false)
        {
            return error;
        }

        if (probability <= 0 || probability >= 1 || alpha <= 0 || beta <= 0 || lower >= upper)
        {
            return Value.Num;
        }

        double scaled = Special.Solve(value => Special.BetaRegularized(alpha, beta, value), probability, 0, 1, true);

        return Finite(lower + (scaled * (upper - lower)));
    }

    /// <summary>GAMMA.INV(p, alpha, beta): the x where the cumulative gamma distribution with scale beta is p.</summary>
    private static Value GammaInverse(FunctionCall call)
    {
        if (call.TryNumber(0, out double probability, out Value error) == false
            || call.TryNumber(1, out double shape, out error) == false
            || call.TryNumber(2, out double scale, out error) == false)
        {
            return error;
        }

        if (probability < 0 || probability >= 1 || shape <= 0 || scale <= 0)
        {
            return Value.Num;
        }

        if (probability == 0)
        {
            return Value.FromNumber(0);
        }

        double value;

        // Solved on the smaller tail, where the function is still steep enough to tell values apart.
        if (probability <= 0.5)
        {
            value = Special.Solve(point => Special.GammaP(shape, point), probability, 0, Math.Max(1, shape), true);
        }
        else
        {
            value = Special.Solve(point => Special.GammaQ(shape, point), 1 - probability, 0, Math.Max(1, shape), false);
        }

        return Finite(value * scale);
    }

    /// <summary>F.INV.RT(p, d1, d2): the F where the right tail is p, solved on the beta variable d2 / (d2 + d1·F).</summary>
    private static Value FInverseRightTail(FunctionCall call)
    {
        if (call.TryNumber(0, out double probability, out Value error) == false
            || call.TryNumber(1, out double firstValue, out error) == false
            || call.TryNumber(2, out double secondValue, out error) == false)
        {
            return error;
        }

        double first = Math.Truncate(firstValue);
        double second = Math.Truncate(secondValue);

        if (probability <= 0 || probability > 1 || first < 1 || second < 1 || first > 1e10 || second > 1e10)
        {
            return Value.Num;
        }

        if (probability == 1)
        {
            return Value.FromNumber(0);
        }

        // The right tail at F is I_y(d2/2, d1/2) with y = d2 / (d2 + d1·F), which grows with y.
        double share = Special.Solve(value => Special.BetaRegularized(second / 2, first / 2, value), probability, 0, 1, true);

        if (share <= 0)
        {
            return Value.Num;
        }

        return Finite(second * (1 - share) / (first * share));
    }

    /// <summary>BINOM.INV(trials, p, alpha): the smallest number of successes whose cumulative probability is at least alpha.</summary>
    private static Value BinomialInverse(FunctionCall call)
    {
        if (call.TryNumber(0, out double trialValue, out Value error) == false
            || call.TryNumber(1, out double probability, out error) == false
            || call.TryNumber(2, out double alpha, out error) == false)
        {
            return error;
        }

        double trials = Math.Truncate(trialValue);

        if (trials < 0 || probability <= 0 || probability >= 1 || alpha <= 0 || alpha >= 1)
        {
            return Value.Num;
        }

        // The cumulative probability only grows with the successes, so a binary search over
        // [0, trials] needs some 34 steps however many trials there are.
        double low = 0;
        double high = trials;

        while (low < high)
        {
            double middle = Math.Floor((low + high) / 2);

            if (BinomialCumulative(middle, trials, probability) >= alpha)
            {
                high = middle;
            }
            else
            {
                low = middle + 1;
            }
        }

        return Value.FromNumber(low);
    }

    private static double BinomialCumulative(double successes, double trials, double probability)
    {
        if (successes >= trials || probability == 0)
        {
            return 1;
        }

        if (probability == 1)
        {
            return 0;
        }

        return Special.BetaRegularized(trials - successes, successes + 1, 1 - probability);
    }

    /// <summary>
    /// HYPGEOM.DIST(s, n, M, N, cumulative), and HYPGEOMDIST(s, n, M, N) for the probability alone:
    /// s successes in a sample of n drawn from N, of which M are successes.
    /// </summary>
    private static Value Hypergeometric(FunctionCall call, bool legacy)
    {
        bool cumulative = false;

        if (call.TryNumber(0, out double successValue, out Value error) == false
            || call.TryNumber(1, out double sampleValue, out error) == false
            || call.TryNumber(2, out double populationSuccessValue, out error) == false
            || call.TryNumber(3, out double populationValue, out error) == false)
        {
            return error;
        }

        if (legacy == false && call.TryBool(4, out cumulative, out error) == false)
        {
            return error;
        }

        double successes = Math.Truncate(successValue);
        double sample = Math.Truncate(sampleValue);
        double populationSuccesses = Math.Truncate(populationSuccessValue);
        double population = Math.Truncate(populationValue);
        double least = Math.Max(0, sample - population + populationSuccesses);
        double most = Math.Min(sample, populationSuccesses);

        // Only counts that cannot describe a population are #NUM!; an outcome the draw cannot give
        // has probability 0, as Excel 365 has it (the documentation says #NUM! for more of them).
        if (successes < 0 || sample < 0 || populationSuccesses < 0 || population <= 0 || sample > population || populationSuccesses > population)
        {
            return Value.Num;
        }

        if (successes < least)
        {
            return Value.FromNumber(0);
        }

        if (successes > most)
        {
            if (cumulative == true)
            {
                return Value.FromNumber(1);
            }

            return Value.FromNumber(0);
        }

        double probability = Math.Exp(HypergeometricLog(successes, sample, populationSuccesses, population));

        if (cumulative == false)
        {
            return Value.FromNumber(probability);
        }

        // The terms rise to the mode and fall after it. Below the mode the sum runs down from s; above
        // it the sum of the tail after s runs up and is taken from 1. Either way the terms only get
        // smaller, so the series stops when they no longer count, after some √N terms at most.
        double mode = Math.Floor((sample + 1) * (populationSuccesses + 1) / (population + 2));

        if (successes <= mode)
        {
            double sum = probability;
            double term = probability;

            for (double count = successes; count > least; count--)
            {
                // P(count - 1) / P(count) = count (N - M - n + count) / ((M - count + 1)(n - count + 1)).
                term *= count * (population - populationSuccesses - sample + count) / ((populationSuccesses - count + 1) * (sample - count + 1));
                sum += term;

                if (term < sum * Negligible)
                {
                    break;
                }
            }

            return Value.FromNumber(Math.Min(1, sum));
        }

        double tail = 0;
        double next = probability;

        for (double count = successes; count < most; count++)
        {
            // P(count + 1) / P(count) = (M - count)(n - count) / ((count + 1)(N - M - n + count + 1)).
            next *= (populationSuccesses - count) * (sample - count) / ((count + 1) * (population - populationSuccesses - sample + count + 1));
            tail += next;

            if (next < tail * Negligible)
            {
                break;
            }
        }

        return Value.FromNumber(Math.Max(0, 1 - tail));
    }

    private static double HypergeometricLog(double successes, double sample, double populationSuccesses, double population)
    {
        return LogCombinations(populationSuccesses, successes)
            + LogCombinations(population - populationSuccesses, sample - successes)
            - LogCombinations(population, sample);
    }

    private static double LogCombinations(double total, double chosen)
    {
        return Special.LogGamma(total + 1) - Special.LogGamma(chosen + 1) - Special.LogGamma(total - chosen + 1);
    }

    /// <summary>
    /// NEGBINOM.DIST(f, s, p, cumulative), and NEGBINOMDIST(f, s, p) for the probability alone:
    /// f failures before the s-th success, each trial a success with probability p.
    /// </summary>
    private static Value NegativeBinomial(FunctionCall call, bool legacy)
    {
        bool cumulative = false;

        if (call.TryNumber(0, out double failureValue, out Value error) == false
            || call.TryNumber(1, out double successValue, out error) == false
            || call.TryNumber(2, out double probability, out error) == false)
        {
            return error;
        }

        if (legacy == false && call.TryBool(3, out cumulative, out error) == false)
        {
            return error;
        }

        double failures = Math.Truncate(failureValue);
        double successes = Math.Truncate(successValue);

        if (failures < 0 || successes < 1 || probability <= 0 || probability >= 1)
        {
            return Value.Num;
        }

        if (cumulative == true)
        {
            return Value.FromNumber(Special.BetaRegularized(successes, failures + 1, probability));
        }

        double logProbability = LogCombinations(failures + successes - 1, successes - 1) + (successes * Math.Log(probability)) + (failures * double.LogP1(-probability));

        return Value.FromNumber(Math.Exp(logProbability));
    }

    /// <summary>
    /// T.TEST(array1, array2, tails, type): the probability of Student's t. Type 1 is paired,
    /// 2 two samples with equal variance, 3 two samples with unequal variance (Welch).
    /// </summary>
    private static Value TTest(FunctionCall call)
    {
        if (call.TryNumber(2, out double tailValue, out Value error) == false || call.TryNumber(3, out double typeValue, out error) == false)
        {
            return error;
        }

        double tails = Math.Truncate(tailValue);
        double type = Math.Truncate(typeValue);

        if (tails is not (1 or 2) || type is not (1 or 2 or 3))
        {
            return Value.Num;
        }

        double statistic;
        double freedom;

        if (type == 1)
        {
            if (StatisticalFunctions.TryPairs(call, 0, 1, out List<double> firsts, out List<double> seconds, out error) == false)
            {
                return error;
            }

            List<double> differences = [];

            for (int index = 0; index < firsts.Count; index++)
            {
                differences.Add(firsts[index] - seconds[index]);
            }

            if (differences.Count < 2)
            {
                return Value.Div0;
            }

            double variance = StatisticalFunctions.SumOfSquares(differences) / (differences.Count - 1);

            if (variance == 0)
            {
                return Value.Div0;
            }

            statistic = StatisticalFunctions.Mean(differences) / Math.Sqrt(variance / differences.Count);
            freedom = differences.Count - 1;
        }
        else
        {
            if (StatisticalFunctions.TryNumbersOf(call, 0, false, out List<double> firsts, out error) == false
                || StatisticalFunctions.TryNumbersOf(call, 1, false, out List<double> seconds, out error) == false)
            {
                return error;
            }

            double firstCount = firsts.Count;
            double secondCount = seconds.Count;

            if (firstCount < 2 || secondCount < 2)
            {
                return Value.Div0;
            }

            double firstVariance = StatisticalFunctions.SumOfSquares(firsts) / (firstCount - 1);
            double secondVariance = StatisticalFunctions.SumOfSquares(seconds) / (secondCount - 1);
            double difference = StatisticalFunctions.Mean(firsts) - StatisticalFunctions.Mean(seconds);

            if (type == 2)
            {
                freedom = firstCount + secondCount - 2;
                double pooled = (((firstCount - 1) * firstVariance) + ((secondCount - 1) * secondVariance)) / freedom;
                double spread = pooled * ((1 / firstCount) + (1 / secondCount));

                if (spread == 0)
                {
                    return Value.Div0;
                }

                statistic = difference / Math.Sqrt(spread);
            }
            else
            {
                double firstShare = firstVariance / firstCount;
                double secondShare = secondVariance / secondCount;
                double spread = firstShare + secondShare;

                if (spread == 0)
                {
                    return Value.Div0;
                }

                statistic = difference / Math.Sqrt(spread);
                freedom = spread * spread / ((firstShare * firstShare / (firstCount - 1)) + (secondShare * secondShare / (secondCount - 1)));
            }
        }

        double tail = 0.5 * Special.BetaRegularized(freedom / 2, 0.5, freedom / (freedom + (statistic * statistic)));

        return Value.FromNumber(tails * tail);
    }

    /// <summary>F.TEST(array1, array2): the two-tailed probability that the two variances are not different.</summary>
    private static Value FTest(FunctionCall call)
    {
        if (StatisticalFunctions.TryNumbersOf(call, 0, false, out List<double> firsts, out Value error) == false
            || StatisticalFunctions.TryNumbersOf(call, 1, false, out List<double> seconds, out error) == false)
        {
            return error;
        }

        if (firsts.Count < 2 || seconds.Count < 2)
        {
            return Value.Div0;
        }

        double first = firsts.Count - 1;
        double second = seconds.Count - 1;
        double firstVariance = StatisticalFunctions.SumOfSquares(firsts) / first;
        double secondVariance = StatisticalFunctions.SumOfSquares(seconds) / second;

        if (firstVariance == 0 || secondVariance == 0)
        {
            return Value.Div0;
        }

        double ratio = firstVariance / secondVariance;
        double left = Special.BetaRegularized(first / 2, second / 2, first * ratio / ((first * ratio) + second));
        double right = Special.BetaRegularized(second / 2, first / 2, second / ((first * ratio) + second));

        return Value.FromNumber(Math.Min(1, 2 * Math.Min(left, right)));
    }

    /// <summary>
    /// CHISQ.TEST(actual, expected): the right tail of the chi-squared statistic of two ranges of
    /// the same shape. The degrees of freedom are (rows - 1)(columns - 1), or one less than the
    /// count for a single row or column.
    /// </summary>
    private static Value ChiSquareTest(FunctionCall call)
    {
        if (call.TryArray(0, out ValueArray actual, out Value error) == false || call.TryArray(1, out ValueArray expected, out error) == false)
        {
            return error;
        }

        if (actual.Rows != expected.Rows || actual.Columns != expected.Columns)
        {
            return Value.NA;
        }

        double freedom = (actual.Rows - 1.0) * (actual.Columns - 1.0);

        if (actual.Rows == 1)
        {
            freedom = actual.Columns - 1;
        }
        else if (actual.Columns == 1)
        {
            freedom = actual.Rows - 1;
        }

        if (freedom < 1)
        {
            return Value.NA;
        }

        double statistic = 0;

        for (int row = 0; row < actual.Rows; row++)
        {
            for (int column = 0; column < actual.Columns; column++)
            {
                Value observed = actual[row, column];
                Value wanted = expected[row, column];

                if (observed.IsError == true)
                {
                    return observed;
                }

                if (wanted.IsError == true)
                {
                    return wanted;
                }

                if (observed.Kind != ValueKind.Number || wanted.Kind != ValueKind.Number)
                {
                    continue;
                }

                if (wanted.Number == 0)
                {
                    return Value.Div0;
                }

                if (wanted.Number < 0)
                {
                    return Value.Num;
                }

                double difference = observed.Number - wanted.Number;
                statistic += difference * difference / wanted.Number;
            }
        }

        return Value.FromNumber(Special.GammaQ(freedom / 2, statistic / 2));
    }

    /// <summary>Z.TEST(array, x, [sigma]): the one-tailed probability of the z-test; without sigma the sample's own standard deviation.</summary>
    private static Value ZTest(FunctionCall call)
    {
        if (StatisticalFunctions.TryNumbersOf(call, 0, false, out List<double> numbers, out Value error) == false
            || call.TryNumber(1, out double hypothesis, out error) == false)
        {
            return error;
        }

        if (numbers.Count == 0)
        {
            return Value.NA;
        }

        // One value is too few, also when the deviation is given.
        if (numbers.Count < 2)
        {
            return Value.Div0;
        }

        double deviation;

        if (call.IsMissing(2) == false)
        {
            if (call.TryNumber(2, out deviation, out error) == false)
            {
                return error;
            }

            if (deviation <= 0)
            {
                return Value.Num;
            }
        }
        else
        {
            deviation = Math.Sqrt(StatisticalFunctions.SumOfSquares(numbers) / (numbers.Count - 1));

            if (deviation == 0)
            {
                return Value.Div0;
            }
        }

        double score = (StatisticalFunctions.Mean(numbers) - hypothesis) / (deviation / Math.Sqrt(numbers.Count));

        return Value.FromNumber(1 - Special.NormalCdf(score));
    }

    private static Value Finite(double value)
    {
        if (double.IsFinite(value) == false)
        {
            return Value.Num;
        }

        return Value.FromNumber(value);
    }
}
