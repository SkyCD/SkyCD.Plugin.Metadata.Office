using System.Reflection;
using SkyCD.Testing;
using Xunit;

namespace SkyCD.Plugin.Metadata.Office.Tests;

public sealed class PluginAssemblyTests
{
    [Fact]
    public void AssemblyExposesPluginCapabilities()
    {
        var metadata = PluginAssemblyMetadata.Inspect(Assembly.Load("SkyCD.Plugin.Metadata.Office"));

        Assert.NotEmpty(metadata.CapabilityTypes);
    }
}
