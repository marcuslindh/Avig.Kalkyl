namespace Avig.Kalkyl.Features;

/// <summary>Every sample, in the order of their folders.</summary>
public static class Catalog
{
    /// <summary>The samples: each class in this assembly that derives from <see cref="FeatureSample"/>.</summary>
    public static IReadOnlyList<FeatureSample> All { get; } =
    [
        .. typeof(FeatureSample).Assembly.GetTypes()
            .Where(type => type.IsAbstract == false && type.IsSubclassOf(typeof(FeatureSample)) == true)
            .Select(type => (FeatureSample)Activator.CreateInstance(type)!)
            .OrderBy(sample => sample.Folder, StringComparer.Ordinal),
    ];
}
