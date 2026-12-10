namespace OutlookPst.Tests.Support;

/// <summary>
/// Tests that measure the memory of the whole process, which tests running beside them would add to: they run after
/// the others, one at a time.
/// </summary>
[CollectionDefinition(nameof(RunsAlone), DisableParallelization = true)]
public sealed class RunsAlone;
