using System.Reflection;

[assembly: AssemblyProduct("Enhanced Search for Word & WPS")]
[assembly: AssemblyVersion(ProductInfo.Version + ".0")]
[assembly: AssemblyFileVersion(ProductInfo.Version + ".0")]
[assembly: AssemblyInformationalVersion(ProductInfo.Version)]

// Shared by the COM server and the setup EXE. The WPS JS registration ID is independent.
internal static class ProductInfo
{
    public const string Version = "1.3.0";
}
