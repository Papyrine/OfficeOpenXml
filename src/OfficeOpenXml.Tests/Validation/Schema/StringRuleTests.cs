namespace OfficeOpenXml.Tests.Validation.Schema;

/// <summary>
/// Validates attribute values against each kind of rule that a string can have.
/// </summary>
public class StringRuleTests
{
    readonly OpenXmlValidator validator = new();
    readonly ValidationLog log = new();

    [Test]
    public async Task SingleValues()
    {
        Validate<Token>("a b", " a", "a  b", string.Empty);
        Validate<Id>("a1", "1a", string.Empty);
        Validate<NcName>("a1", "a:b", string.Empty, new string('a', 255), new string('a', 256));
        Validate<QName>("a:b", "a", "a:b:c", string.Empty);
        Validate<Address>("http://localhost/a", "http://", string.Empty);
        Validate<Pattern>("1,2", "1,a", string.Empty);
        Validate<Length>("ab", "abc", string.Empty);
        Validate<MinAndMaxLength>("ab", "abcd", "a", string.Empty);

        await Verify(log.ToString());
    }

    [Test]
    public async Task Lists()
    {
        ValidateList<Token>("a b");
        ValidateList<QName>("a:b b", "b a:b:c");
        ValidateList<Pattern>("1,2 -3,4", "1,2 a 3,4 b");
        ValidateList<Length>("ab cd", "ab abc a");
        ValidateList<MinAndMaxLength>("ab abc", "ab a", "ab abcd");

        await Verify(log.ToString());
    }

    void Validate<T>(params string[] values)
        where T : IRule, new()
    {
        foreach (var value in values)
        {
            log.Validate(validator, new ValueElement<T>
            {
                Value = value
            });
        }
    }

    void ValidateList<T>(params string[] values)
        where T : IRule, new()
    {
        foreach (var value in values)
        {
            log.Validate(validator, new ListElement<T>
            {
                Values = new()
                {
                    InnerText = value
                }
            });
        }
    }

    interface IRule
    {
        StringValidator Create();
    }

    class Token : IRule
    {
        public StringValidator Create() => new()
        {
            IsToken = true
        };
    }

    class Id : IRule
    {
        public StringValidator Create() => new()
        {
            IsId = true
        };
    }

    class NcName : IRule
    {
        public StringValidator Create() => new()
        {
            IsNcName = true
        };
    }

    class QName : IRule
    {
        public StringValidator Create() => new()
        {
            IsQName = true
        };
    }

    class Address : IRule
    {
        public StringValidator Create() => new()
        {
            IsUri = true
        };
    }

    class Pattern : IRule
    {
        // Only the patterns in the schema can be used
        public StringValidator Create() => new()
        {
            Pattern = "-?[0-9]+,-?[0-9]+"
        };
    }

    class Length : IRule
    {
        public StringValidator Create() => new()
        {
            Length = 2
        };
    }

    class MinAndMaxLength : IRule
    {
        public StringValidator Create() => new()
        {
            MinLength = 2,
            MaxLength = 3
        };
    }

    abstract class RuleElement<T> : OpenXmlLeafElement
        where T : IRule, new()
    {
        internal override void ConfigureMetadata(ElementMetadata.Builder builder)
        {
            base.ConfigureMetadata(builder);
            var name = new OpenXmlQualifiedName("http://schemas.openxmlformats.org/wordprocessingml/2006/main", typeof(T).Name);
            builder.SetSchema(new(name, name));
        }
    }

    class ValueElement<T> : RuleElement<T>
        where T : IRule, new()
    {
        public StringValue? Value
        {
            get => GetAttribute<StringValue>();
            set => SetAttribute(value);
        }

        internal override void ConfigureMetadata(ElementMetadata.Builder builder)
        {
            base.ConfigureMetadata(builder);
            builder.AddElement<ValueElement<T>>()
                .AddAttribute("value", _ => _.Value, _ => _.AddValidator(new T().Create()));
        }
    }

    class ListElement<T> : RuleElement<T>
        where T : IRule, new()
    {
        public ListValue<StringValue>? Values
        {
            get => GetAttribute<ListValue<StringValue>>();
            set => SetAttribute(value);
        }

        internal override void ConfigureMetadata(ElementMetadata.Builder builder)
        {
            base.ConfigureMetadata(builder);
            builder.AddElement<ListElement<T>>()
                .AddAttribute("values", _ => _.Values, _ => _.AddValidator(new T().Create()));
        }
    }
}
