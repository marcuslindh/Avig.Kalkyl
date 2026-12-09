namespace Avig.Kalkyl.Features;

/// <summary>
/// One sample: a folder with <c>Sample.cs</c>, whose <c>#region sample</c> is the code the README shows,
/// and the README the program writes from it. The sample runs in a folder of its own, so the files it
/// opens and saves have plain names, as in the README.
/// </summary>
public abstract class FeatureSample
{
    /// <summary>The folder, such as <c>12-create-a-workbook</c>: the number gives the order.</summary>
    public abstract string Folder { get; }

    /// <summary>The heading.</summary>
    public abstract string Title { get; }

    /// <summary>What the sample shows, in Markdown: the README's text before the code.</summary>
    public abstract string Description { get; }

    /// <summary>The workbook the picture is taken of, or empty for a sample whose result is its output.</summary>
    public virtual string ResultFile => string.Empty;

    /// <summary>The sheet of <see cref="ResultFile"/> the picture is taken of.</summary>
    public virtual string ResultSheet => string.Empty;

    /// <summary>The cells the picture covers, with every drawing over them.</summary>
    public virtual string ResultRange => string.Empty;

    /// <summary>A sentence on the files the sample starts from, which <see cref="PrepareAsync"/> makes, or empty.</summary>
    public virtual string Prepared => string.Empty;

    /// <summary>Whether the sample has a picture.</summary>
    public bool HasPicture => ResultFile.Length > 0;

    /// <summary>Makes the files the sample starts from, in the current folder. Not shown in the README.</summary>
    public virtual Task PrepareAsync()
    {
        return Task.CompletedTask;
    }

    /// <summary>The sample, in the current folder.</summary>
    public abstract Task RunAsync();
}
