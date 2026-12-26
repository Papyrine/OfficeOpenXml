// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Spreadsheet;
using X15 = OfficeOpenXml.Office2013.Excel;

namespace OfficeOpenXml.Tests.Pivot;

public class ConnectionTestEntities
{
    string? ConnectionString { get; }

    string? DBCommandText { get; }

    string? ConnectionExtUri { get; }

    uint ConnectionId { get; }

    string? ConnectionOdcFile { get; }

    string? ConnectionName { get; }

    uint ConnectionType { get; }

    byte ConnectionRefreshedVersion { get; }

    byte ConnectionMinRefreshedVersion { get; }

    bool ConnectionBackground { get; }

    string? X15ConnectionId { get; }

    bool X15ConnectionAutoDelete { get; }

    public ConnectionTestEntities(Stream stream)
    {
        using var package = SpreadsheetDocument.Open(stream, false);
        var connectionsPart = package.WorkbookPart!.ConnectionsPart;
        foreach (Connection connection in connectionsPart!.Connections!)
        {
            if (connection.Id! == 1)
            {
                ConnectionId = connection.Id!;
                ConnectionOdcFile = connection.ConnectionFile;
                ConnectionName = connection.Name;
                ConnectionType = connection.Type!;
                ConnectionRefreshedVersion = connection.RefreshedVersion!;
                ConnectionMinRefreshedVersion = connection.MinRefreshableVersion!;
                ConnectionBackground = connection.Background!;
            }
        }

        var x15connection = connectionsPart.Connections.Descendants<X15.Connection>().FirstOrDefault();
        if (x15connection is null)
        {
            throw new("Unable to obtain the X15.Connection.");
        }

        X15ConnectionId = x15connection.Id;
        X15ConnectionAutoDelete = x15connection.AutoDelete!;

        var connectionExtension = new ConnectionExtension(x15connection.Parent!.OuterXml);
        ConnectionExtUri = connectionExtension.Uri;

        var oleDbPrpoperties = x15connection.OleDbPrpoperties;
        ConnectionString = oleDbPrpoperties!.Connection;
        var dbCommand = oleDbPrpoperties.DbCommand;
        DBCommandText = dbCommand!.Text;
    }

    internal static async Task VerifyConnection(Stream stream)
    {
        using var package = SpreadsheetDocument.Open(stream, false);
        var connectionsPart = package.WorkbookPart!.ConnectionsPart;
        var connection = connectionsPart!.Connections!.Descendants<X15.Connection>().First(e => e.Descendants<X15.OleDbPrpoperties>().Any());
        await Assert.That(connection is not null).IsTrue().Because("Unable to obtain the X15.Connection");

        var oleDbPrpoperties = connection!.OleDbPrpoperties;
        await Assert.That(oleDbPrpoperties is not null).IsTrue().Because("Unable to obtain the X15.OleDbPrpoperties");

        string connectionString = oleDbPrpoperties!.Connection!;
        await Assert.That(connectionString is not null).IsTrue().Because("Unable to obtain the X15.OleDbPrpoperties on Connection");

        var dbCommand = oleDbPrpoperties.DbCommand;
        await Assert.That(dbCommand is not null).IsTrue().Because("Unable to obtain the X15.DbCommand");
    }

    internal void EditElement(Stream stream)
    {
        using var package = SpreadsheetDocument.Open(stream, true);
        var connectionsPart = package.WorkbookPart!.ConnectionsPart;
        var connection = connectionsPart!.Connections!.Descendants<X15.Connection>().First();

        var oleDbPrpoperties = connection.OleDbPrpoperties;
        oleDbPrpoperties!.Connection = ConnectionString;

        var dbCommand = oleDbPrpoperties.DbCommand;
        dbCommand!.Text = DBCommandText;
    }

    internal async Task VerifyElement(Stream stream)
    {
        using var package = SpreadsheetDocument.Open(stream, false);
        var connectionsPart = package.WorkbookPart!.ConnectionsPart;
        var connection = connectionsPart!.Connections!.Descendants<X15.Connection>().First();

        var oleDbPrpoperties = connection.OleDbPrpoperties;
        await Assert.That((string?)oleDbPrpoperties!.Connection).IsEqualTo(ConnectionString);

        var dbCommand = oleDbPrpoperties.DbCommand;
        await Assert.That((string?)dbCommand!.Text).IsEqualTo(DBCommandText);
    }

    internal static void DeleteElement(Stream stream)
    {
        using var package = SpreadsheetDocument.Open(stream, true);
        var connectionsPart = package.WorkbookPart!.ConnectionsPart;
        var connection = connectionsPart!.Connections!.Descendants<X15.Connection>().First();

        var oleDbPrpoperties = connection.OleDbPrpoperties;

        oleDbPrpoperties!.DbCommand!.Remove();

        oleDbPrpoperties.Remove();

        connection.Parent!.Parent!.Parent!.Remove();
    }

    internal static async Task VerifyDeletedElement(Stream stream)
    {
        using var package = SpreadsheetDocument.Open(stream, false);
        var hasConnection = false;
        foreach (Connection connection in package.WorkbookPart!.ConnectionsPart!.Connections!)
        {
            if (connection.Id! == 1)
            {
                hasConnection = true;
            }
        }

        await Assert.That(hasConnection).IsFalse().Because("Connection is not delete.");
    }

    internal void AddElement(Stream stream)
    {
        using var package = SpreadsheetDocument.Open(stream, true);

        var x15connection = new X15.Connection
        {
            Id = X15ConnectionId,
            AutoDelete = X15ConnectionAutoDelete
        };
        x15connection.OleDbPrpoperties = new()
        {
            Connection = ConnectionString
        };
        x15connection.OleDbPrpoperties.DbCommand = new()
        {
            Text = DBCommandText
        };

        var connectionExtension = new ConnectionExtension
        {
            Uri = ConnectionExtUri
        };
        var connection = new Connection
        {
            Id = ConnectionId,
            ConnectionFile = ConnectionOdcFile,
            Name = ConnectionName,
            Type = ConnectionType,
            RefreshedVersion = ConnectionRefreshedVersion,
            MinRefreshableVersion = ConnectionMinRefreshedVersion,
            Background = ConnectionBackground
        };
        var connectionExtensionList = new ConnectionExtensionList();

        connectionExtension.AppendChild(x15connection);

        connectionExtensionList.AppendChild(connectionExtension);

        connection.AppendChild(connectionExtensionList);

        package.WorkbookPart!.ConnectionsPart!.Connections!.Append(connection);
    }

    internal async Task VerifyAddedElement(Stream stream)
    {
        using var package = SpreadsheetDocument.Open(stream, true);
        var connectionsPart = package.WorkbookPart!.ConnectionsPart;

        X15.Connection? connection = null;

        foreach (var x15connection in connectionsPart!.Connections!.Descendants<X15.Connection>())
        {
            if (x15connection.OleDbPrpoperties is not null)
            {
                connection = x15connection;
            }
        }

        await Assert.That(connection!.OleDbPrpoperties is not null).IsTrue().Because("Missing X15.OleDbPrpoperties element.");
        await Assert.That((string?)connection.OleDbPrpoperties!.Connection).IsEqualTo(ConnectionString);

        await Assert.That(connection.OleDbPrpoperties is not null).IsTrue().Because("Missing X15.DbCommand element.");
        await Assert.That((string?)connection.OleDbPrpoperties!.DbCommand!.Text).IsEqualTo(DBCommandText);
    }
}
