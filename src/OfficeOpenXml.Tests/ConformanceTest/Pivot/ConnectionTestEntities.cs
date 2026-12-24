// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using OfficeOpenXml.Packaging;
using OfficeOpenXml.Spreadsheet;
using X15 = OfficeOpenXml.Office2013.Excel;

namespace OfficeOpenXml.Tests.Pivot
{
    public class ConnectionTestEntities
    {
        string ConnectionString { get; set; }

        string DBCommandText { get; set; }

        string ConnectionExtUri { get; set; }

        uint ConnectionId { get; set; }

        string ConnectionOdcFile { get; set; }

        string ConnectionName { get; set; }

        uint ConnectionType { get; set; }

        byte ConnectionRefreshedVersion { get; set; }

        byte ConnectionMinRefreshedVersion { get; set; }

        bool ConnectionBackground { get; set; }

        string X15ConnectionId { get; set; }

        bool X15ConnectionAutoDelete { get; set; }

        public ConnectionTestEntities(Stream stream)
        {
            using (var package = SpreadsheetDocument.Open(stream, false))
            {
                var connectionsPart = package.WorkbookPart.ConnectionsPart;
                foreach (Connection connection in connectionsPart.Connections)
                {
                    if (connection.Id == 1)
                    {
                        ConnectionId = connection.Id;
                        ConnectionOdcFile = connection.ConnectionFile;
                        ConnectionName = connection.Name;
                        ConnectionType = connection.Type;
                        ConnectionRefreshedVersion = connection.RefreshedVersion;
                        ConnectionMinRefreshedVersion = connection.MinRefreshableVersion;
                        ConnectionBackground = connection.Background;
                    }
                }

                var x15connection = connectionsPart.Connections.Descendants<X15.Connection>().FirstOrDefault();
                if (x15connection is null)
                {
                    throw new Exception("Unable to obtain the X15.Connection.");
                }

                X15ConnectionId = x15connection.Id;
                X15ConnectionAutoDelete = x15connection.AutoDelete;

                var connectionExtension = new ConnectionExtension(x15connection.Parent.OuterXml);
                ConnectionExtUri = connectionExtension.Uri;

                var oleDbPrpoperties = x15connection.OleDbPrpoperties;
                ConnectionString = oleDbPrpoperties.Connection;
                var dbCommand = oleDbPrpoperties.DbCommand;
                DBCommandText = dbCommand.Text;
            }
        }

        internal async Task VerifyConnection(Stream stream)
        {
            using (var package = SpreadsheetDocument.Open(stream, false))
            {
                var connectionsPart = package.WorkbookPart.ConnectionsPart;
                var connection = connectionsPart.Connections.Descendants<X15.Connection>().Where(e => e.Descendants<X15.OleDbPrpoperties>().Any()).First();
                await Assert.That(connection is not null).IsTrue().Because("Unable to obtain the X15.Connection");

                var oleDbPrpoperties = connection.OleDbPrpoperties;
                await Assert.That(oleDbPrpoperties is not null).IsTrue().Because("Unable to obtain the X15.OleDbPrpoperties");

                var dbTables = oleDbPrpoperties.DbTables;

                string connectionString = oleDbPrpoperties.Connection;
                await Assert.That(connectionString is not null).IsTrue().Because("Unable to obtain the X15.OleDbPrpoperties on Connection");

                var dbCommand = oleDbPrpoperties.DbCommand;
                await Assert.That(dbCommand is not null).IsTrue().Because("Unable to obtain the X15.DbCommand");
            }
        }

        internal void EditElement(Stream stream)
        {
            using (var package = SpreadsheetDocument.Open(stream, true))
            {
                var connectionsPart = package.WorkbookPart.ConnectionsPart;
                var connection = connectionsPart.Connections.Descendants<X15.Connection>().First();

                var oleDbPrpoperties = connection.OleDbPrpoperties;
                oleDbPrpoperties.Connection = ConnectionString;
                Console.WriteLine("Edited the OleDbPrpoperties connection");

                var dbCommand = oleDbPrpoperties.DbCommand;
                dbCommand.Text = DBCommandText;
                Console.WriteLine("Edited the DbCommand.");
            }
        }

        internal async Task VerifyElement(Stream stream)
        {
            using (var package = SpreadsheetDocument.Open(stream, false))
            {
                var connectionsPart = package.WorkbookPart.ConnectionsPart;
                var connection = connectionsPart.Connections.Descendants<X15.Connection>().First();

                var oleDbPrpoperties = connection.OleDbPrpoperties;
                await Assert.That((string)oleDbPrpoperties.Connection).IsEqualTo(ConnectionString);

                var dbCommand = oleDbPrpoperties.DbCommand;
                await Assert.That((string)dbCommand.Text).IsEqualTo(DBCommandText);
            }
        }

        internal void DeleteElement(Stream stream)
        {
            using (var package = SpreadsheetDocument.Open(stream, true))
            {
                var connectionsPart = package.WorkbookPart.ConnectionsPart;
                var connection = connectionsPart.Connections.Descendants<X15.Connection>().First();

                var oleDbPrpoperties = connection.OleDbPrpoperties;

                oleDbPrpoperties.DbCommand.Remove();
                Console.WriteLine("Deleted The DbCommand.");

                oleDbPrpoperties.Remove();
                Console.WriteLine("Deleted The OleDbPrpoperties.");

                connection.Parent.Parent.Parent.Remove();
                Console.WriteLine("Deleted The Connection.");
            }
        }

        internal async Task VerifyDeletedElement(Stream stream)
        {
            using (var package = SpreadsheetDocument.Open(stream, false))
            {
                var hasConnection = false;
                foreach (Connection connection in package.WorkbookPart.ConnectionsPart.Connections)
                {
                    if (connection.Id == 1)
                    {
                        hasConnection = true;
                    }
                }

                await Assert.That(hasConnection).IsFalse().Because("Connection is not delete.");
            }
        }

        internal void AddElement(Stream stream)
        {
            using (var package = SpreadsheetDocument.Open(stream, true))
            {
                var connectionsPart = package.WorkbookPart.ConnectionsPart;
                var connectionNum = connectionsPart.Connections.Descendants<X15.Connection>().Count();

                var x15connection = new X15.Connection
                {
                    Id = X15ConnectionId,
                    AutoDelete = X15ConnectionAutoDelete
                };
                x15connection.OleDbPrpoperties = new X15.OleDbPrpoperties
                {
                    Connection = ConnectionString
                };
                x15connection.OleDbPrpoperties.DbCommand = new X15.DbCommand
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

                connectionExtension.AppendChild<X15.Connection>(x15connection);
                Console.WriteLine("Added the X15.Connection.");

                connectionExtensionList.AppendChild<ConnectionExtension>(connectionExtension);
                Console.WriteLine("Added the ConnectionExtension.");

                connection.AppendChild<ConnectionExtensionList>(connectionExtensionList);
                Console.WriteLine("Added the ConnectionExtensionList.");

                package.WorkbookPart.ConnectionsPart.Connections.Append(connection);
                Console.WriteLine("Added the Connection.");
            }
        }

        internal async Task VerifyAddedElement(Stream stream)
        {
            using (var package = SpreadsheetDocument.Open(stream, true))
            {
                var connectionsPart = package.WorkbookPart.ConnectionsPart;

                X15.Connection connection = null;

                foreach (var x15connection in connectionsPart.Connections.Descendants<X15.Connection>())
                {
                    if (x15connection.OleDbPrpoperties is not null)
                    {
                        connection = x15connection;
                    }
                }

                await Assert.That(connection.OleDbPrpoperties is not null).IsTrue().Because("Missing X15.OleDbPrpoperties element.");
                await Assert.That((string)connection.OleDbPrpoperties.Connection).IsEqualTo(ConnectionString);

                await Assert.That(connection.OleDbPrpoperties is not null).IsTrue().Because("Missing X15.DbCommand element.");
                await Assert.That((string)connection.OleDbPrpoperties.DbCommand.Text).IsEqualTo(DBCommandText);
            }
        }
    }
}
