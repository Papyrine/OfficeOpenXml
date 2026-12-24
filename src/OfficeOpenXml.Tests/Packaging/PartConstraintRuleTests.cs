// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

#nullable enable

using System.Text.Json;
using System.Text.Json.Serialization;
using NSubstitute;
using OfficeOpenXml.Features;
using OfficeOpenXml.Packaging;
using OfficeOpenXml.Packaging.Tests;

namespace OfficeOpenXml.Tests
{
    public class PartConstraintRuleTests
    {
        static readonly HashSet<Type> _abstractOpenXmlParts = new HashSet<Type>
        {
            typeof(OpenXmlPart),
            typeof(ExtendedPart),
            typeof(StylesPart),
            typeof(CustomUIPart),
        };

        /// <summary>
        /// The content type, relationship type, target and allowed children of every part.
        /// </summary>
        [Test]
        public async Task PartConstraints()
        {
            var result = GetParts()
                .Select(InitializePart)
                .Select(t =>
                {
                    var targets = t.Features.GetRequired<ITargetFeature>();

                    return new
                    {
                        Name = t.GetType().FullName,
                        ContentType = t.IsContentTypeFixed ? t.ContentType : null,
                        IsContentTypeFixed = t.IsContentTypeFixed,
                        RelationshipType = t.RelationshipType,
                        TargetFileExtension = targets.Extension,
                        TargetName = targets.Name,
                        TargetPath = targets.Path,
                        Parts = t.Features.GetRequired<IPartConstraintFeature>().Rules,
                    };
                })
                .OrderBy(d => d.Name, StringComparer.Ordinal);

            await Verify(TestUtility.Serialize(result), "json");
        }

        static IEnumerable<Type> GetParts() => typeof(SpreadsheetDocument)
            .GetTypeInfo()
            .Assembly
            .GetTypes()
            .Where(t => !t.IsAbstract)
            .Where(typeof(OpenXmlPart).IsAssignableFrom)
            .Where(a => !_abstractOpenXmlParts.Contains(a));

        static OpenXmlPart InitializePart(Type type)
        {
            var part = (OpenXmlPart)Activator.CreateInstance(type, true)!;

            var appType = Substitute.For<IApplicationTypeFeature>();
            appType.Type.Returns(ApplicationType.None);

            part!.Features.Set(appType);

            return part;
        }
    }
}
