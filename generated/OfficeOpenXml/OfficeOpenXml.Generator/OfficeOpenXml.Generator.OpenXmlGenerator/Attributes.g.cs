using System;

[AttributeUsage(AttributeTargets.Class)]
internal sealed class OpenXmlPackageAttribute : Attribute
{
    public OpenXmlPackageAttribute(string packageType)
    {
    }
}