namespace Avig.Kalkyl;

/// <summary>Excel's What-If Analysis, Goal Seek.</summary>
public sealed partial class Worksheet
{
    /// <summary>
    /// Finds the value of a cell that makes a formula give a goal, as Excel's Goal Seek: the changing
    /// cell is tried with value after value (by the secant method, from the value it has) and the
    /// workbook recalculated each time, until the formula is within the maximum change of the goal.
    /// The maximum change and the most tries are those of <see cref="Workbook.Iteration"/> when it is
    /// set, otherwise Excel's defaults, 0.001 and 100, as Goal Seek uses them. When a value is found it
    /// stays in the cell; when none is, the cell gets its value back.
    /// </summary>
    /// <param name="formulaCell">The cell with the formula, on this sheet.</param>
    /// <param name="goal">The value the formula should give.</param>
    /// <param name="changingCell">The cell to change, on this sheet: a number or empty, not a formula.</param>
    /// <param name="cancellationToken">Stops the search; the cell then keeps the value last tried.</param>
    /// <returns>The value found, or Invalid when the cells are wrong or no value was found.</returns>
    public async Task<Result<double>> GoalSeekAsync(CellAddress formulaCell, double goal, CellAddress changingCell, CancellationToken cancellationToken = default)
    {
        Check(formulaCell.Row, formulaCell.Column);
        Check(changingCell.Row, changingCell.Column);

        if (this[formulaCell.Row, formulaCell.Column].Formula is null)
        {
            return Result<double>.Invalid($"The cell {Describe(formulaCell)} has no formula to reach the goal with.");
        }

        Cell changing = this[changingCell.Row, changingCell.Column];

        if (changing.Formula is not null)
        {
            return Result<double>.Invalid($"The cell {Describe(changingCell)} holds a formula; Goal Seek changes a cell with a value.");
        }

        double start = 0;

        if (changing.Value.IsEmpty == false && changing.Value.TryGetNumber(out start) == false)
        {
            return Result<double>.Invalid($"The cell {Describe(changingCell)} holds no number; Goal Seek changes a number.");
        }

        if (double.IsFinite(goal) == false)
        {
            throw new ArgumentOutOfRangeException(nameof(goal), goal, "The goal must be a number.");
        }

        int tries = 100;
        double tolerance = 0.001;

        if (Workbook.Iteration is IterativeCalculation settings)
        {
            tries = settings.MaxIterations;
            tolerance = settings.MaxChange;
        }

        double x0 = start;
        double f0 = await TryAsync(x0) - goal;

        if (Math.Abs(f0) <= tolerance)
        {
            return Result<double>.Success(x0);
        }

        double x1 = x0 + Math.Max(Math.Abs(x0) * 0.01, 0.01);

        for (int attempt = 0; attempt < tries; attempt++)
        {
            double f1 = await TryAsync(x1) - goal;

            if (Math.Abs(f1) <= tolerance)
            {
                return Result<double>.Success(x1);
            }

            double next;

            if (double.IsFinite(f1) == false)
            {
                // The formula failed there (an error, or no number): go back half way.
                next = (x0 + x1) / 2;
            }
            else
            {
                double slope = (f1 - f0) / (x1 - x0);

                if (slope == 0 || double.IsFinite(slope) == false)
                {
                    // Flat: take a bigger step the same way.
                    next = x1 + ((x1 - x0) * 2);
                }
                else
                {
                    next = x1 - (f1 / slope);
                }

                x0 = x1;
                f0 = f1;
            }

            if (double.IsFinite(next) == false || next == x1)
            {
                break;
            }

            x1 = next;
        }

        await TryAsync(start, changing);

        return Result<double>.Invalid($"Goal Seek found no value of {Describe(changingCell)} that makes {Describe(formulaCell)} equal {goal} in {tries} tries.");

        async Task<double> TryAsync(double value, Cell? original = null)
        {
            if (original is Cell cell)
            {
                this[changingCell.Row, changingCell.Column] = cell;
            }
            else
            {
                SetValue(changingCell.Row, changingCell.Column, value);
            }

            await Workbook.RecalculateAsync(RecalculationScope.Changed, cancellationToken);

            if (this[formulaCell.Row, formulaCell.Column].Value.TryGetNumber(out double result) == true)
            {
                return result;
            }

            return double.NaN;
        }
    }

    /// <summary>As <see cref="GoalSeekAsync(CellAddress, double, CellAddress, CancellationToken)"/>, with the cells in A1 notation.</summary>
    /// <param name="formulaCell">The cell with the formula, such as <c>B4</c>.</param>
    /// <param name="goal">The value the formula should give.</param>
    /// <param name="changingCell">The cell to change, such as <c>B1</c>.</param>
    /// <param name="cancellationToken">Stops the search.</param>
    /// <returns>As the other overload.</returns>
    public Task<Result<double>> GoalSeekAsync(string formulaCell, double goal, string changingCell, CancellationToken cancellationToken = default)
    {
        return GoalSeekAsync(ParseAddress(formulaCell), goal, ParseAddress(changingCell), cancellationToken);
    }

    private static string Describe(CellAddress cell)
    {
        return $"{cell} (row {cell.Row}, column {cell.Column})";
    }
}
