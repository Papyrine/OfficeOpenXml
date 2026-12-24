// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.IO;
using System.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Wordprocessing;
using W15 = DocumentFormat.OpenXml.Office2013.Word;

namespace DocumentFormat.OpenXml.Tests.CommentEx
{
    public static class TestEntities
    {
        /// <summary>
        /// Edit Comment and CommentEx
        /// </summary>
        /// <param name="stream">Package stream</param>
        /// <param name="log">Logger</param>
        public static void EditElements(Stream stream)
        {
            using (var package = WordprocessingDocument.Open(stream, true))
            {
                var commentPart = package.MainDocumentPart.WordprocessingCommentsPart;
                var commentExPart = package.MainDocumentPart.WordprocessingCommentsExPart;
                Comment comment = null;
                W15.CommentEx commentEx = null;

                // 2.1 Change comment text
                comment = GetComment(commentPart, CommentIDs.CommentID1);
                var text = comment.Descendants<Text>().First();
                text.Text = CommentStrings.CommentChangeString1;

                // 2.2 Change comment initials attribute
                comment = GetComment(commentPart, CommentIDs.CommentID1);

                comment.Initials = CommentInitials.Initial2;

                // 2.2 Change comment date attribute
                comment.Date = new DateTimeValue(new DateTime(2015, 12, 24, 12, 34, 56, 77));

                // 2.2 Change comment author attribute
                comment.Author = CommentAuthors.Author2;

                // 2.3 Change comment parent-child relationship, Case of parent attribute deletion.
                commentEx = GetCommentEx(commentPart, commentExPart, CommentIDs.CommentID2);
                commentEx.ParaIdParent = null;

                // 2.3 Change comment parent-child relationship, Case of parent attribute appending.
                commentEx = GetCommentEx(commentPart, commentExPart, CommentIDs.CommentID3);
                var comEx = GetCommentEx(commentPart, commentExPart, CommentIDs.CommentID2);
                commentEx.ParaIdParent = comEx.ParaId;

                // 2.4 Change commentEx done attribute, Case of value "1" setting.
                GetCommentEx(commentPart, commentExPart, CommentIDs.CommentID1).Done = true;

                // 2.4 Change commentEx done attribute, Case of value "0" setting.
                GetCommentEx(commentPart, commentExPart, CommentIDs.CommentID3).Done = false;

                // 2.5 Add comment and CommentEx.
                var commentRangeStart1 = new CommentRangeStart();
                commentRangeStart1.Id = CommentIDs.CommentID4;
                var commentRangeEnd1 = new CommentRangeEnd();
                commentRangeEnd1.Id = CommentIDs.CommentID4;

                var paragraph1 = package.MainDocumentPart.Document.Descendants<Paragraph>().Where(e => e.InnerText == CommentBodyStrings.Comment2).First();
                paragraph1.Descendants<Run>().Where(e => e.InnerText == CommentBodyStrings.Comment2).First().InsertBeforeSelf<CommentRangeStart>(commentRangeStart1);
                paragraph1.Descendants<Run>().Where(e => e.InnerText == CommentBodyStrings.Comment2).First().InsertAfterSelf<CommentRangeEnd>(commentRangeEnd1);

                var commentReference1 = new CommentReference();
                commentReference1.Id = CommentIDs.CommentID4;
                var run1 = new Run();
                run1.AppendChild<CommentReference>(commentReference1);

                paragraph1.AppendChild<Run>(run1);
                var comment1 = (Comment)GetComment(commentPart, CommentIDs.CommentID1).Clone();
                comment1.Id = CommentIDs.CommentID4;
                comment1.Descendants<Text>().First().Text = CommentStrings.CommentAppendString1;
                comment1.Descendants<Paragraph>().First().ParagraphId = AppendCommentExIDs.AppendCommentID1;

                commentPart.Comments.AppendChild<Comment>(comment1);

                var commentEx1 = new W15.CommentEx();
                commentEx1.ParaId = AppendCommentExIDs.AppendCommentID1;
                commentExPart.CommentsEx.AppendChild<W15.CommentEx>(commentEx1);

                // 2.5 Add comment and CommentEx.
                var commentRangeStart2 = new CommentRangeStart();
                commentRangeStart2.Id = CommentIDs.CommentID5;
                var commentRangeEnd2 = new CommentRangeEnd();
                commentRangeEnd2.Id = CommentIDs.CommentID5;

                var paragraph2 = package.MainDocumentPart.Document.Descendants<Paragraph>().Where(e => e.InnerText == CommentBodyStrings.Comment2).First();
                paragraph2.Descendants<Run>().Where(e => e.InnerText == CommentBodyStrings.Comment2).First().InsertBeforeSelf<CommentRangeStart>(commentRangeStart2);
                paragraph2.Descendants<Run>().Where(e => e.InnerText == CommentBodyStrings.Comment2).First().InsertAfterSelf<CommentRangeEnd>(commentRangeEnd2);

                var commentReference2 = new CommentReference();
                commentReference2.Id = CommentIDs.CommentID5;
                var run2 = new Run();
                run2.AppendChild<CommentReference>(commentReference2);

                paragraph2.AppendChild<Run>(run2);
                var comment2 = (Comment)GetComment(commentPart, CommentIDs.CommentID2).Clone();
                comment2.Id = CommentIDs.CommentID5;
                comment2.Descendants<Text>().First().Text = CommentStrings.CommentAppendString2;
                comment2.Descendants<Paragraph>().First().ParagraphId = AppendCommentExIDs.AppendCommentID2;

                commentPart.Comments.AppendChild<Comment>(comment2);

                var commentEx2 = new W15.CommentEx();
                commentEx2.ParaId = AppendCommentExIDs.AppendCommentID2;
                commentEx2.ParaIdParent = AppendCommentExIDs.AppendCommentID1;
                commentExPart.CommentsEx.AppendChild<W15.CommentEx>(commentEx2);
            }
        }

        /// <summary>
        /// Verify Comment and CommentEx
        /// </summary>
        /// <param name="stream">Package stream</param>
        /// <param name="log">Logger</param>
        public static async Task VerifyElements(Stream stream)
        {
            using (var package = WordprocessingDocument.Open(stream, false))
            {
                var commentPart = package.MainDocumentPart.WordprocessingCommentsPart;
                var commentExPart = package.MainDocumentPart.WordprocessingCommentsExPart;
                Comment comment = null;
                W15.CommentEx commentEx = null;

                // 2.1 Verifying comment text
                comment = GetComment(commentPart, CommentIDs.CommentID1);
                var text = comment.Descendants<Text>().First();
                await Assert.That(CommentStrings.CommentChangeString1).IsEqualTo(text.Text);

                // 2.2 Verifying comment initials attribute
                comment = GetComment(commentPart, CommentIDs.CommentID1);
                await Assert.That(CommentInitials.Initial2).IsEqualTo(comment.Initials);

                // 2.2 Verifying comment date attribute
                await Assert.That(comment.Date.Value.Year).IsEqualTo(2015);
                await Assert.That(comment.Date.Value.Month).IsEqualTo(12);
                await Assert.That(comment.Date.Value.Day).IsEqualTo(24);
                await Assert.That(comment.Date.Value.Hour).IsEqualTo(12);
                await Assert.That(comment.Date.Value.Minute).IsEqualTo(34);
                await Assert.That(comment.Date.Value.Second).IsEqualTo(56);
                await Assert.That(comment.Date.Value.Millisecond).IsEqualTo(77);

                // 2.2 Verifying comment author attribute
                await Assert.That(CommentAuthors.Author2).IsEqualTo(comment.Author);

                // 2.3 Verifying comment parent-child relationship, Case of parent attribute deletion.
                commentEx = GetCommentEx(commentPart, commentExPart, CommentIDs.CommentID2);
                await Assert.That(commentEx.ParaIdParent).IsNull();

                // 2.3 Verifying comment parent-child relationship, Case of parent attribute appending.
                commentEx = GetCommentEx(commentPart, commentExPart, CommentIDs.CommentID3);
                var comEx = GetCommentEx(commentPart, commentExPart, CommentIDs.CommentID2);
                await Assert.That(GetCommentEx(commentPart, commentExPart, CommentIDs.CommentID2).ParaId.Value).IsEqualTo(commentEx.ParaIdParent.Value);

                // 2.4 Verifying commentEx done attribute, Case of value "1" setting.
                await Assert.That((bool)GetCommentEx(commentPart, commentExPart, CommentIDs.CommentID1).Done).IsTrue();

                // 2.4 Verifying commentEx done attribute, Case of value "0" setting.
                await Assert.That((bool)GetCommentEx(commentPart, commentExPart, CommentIDs.CommentID3).Done).IsFalse();

                // 2.5 Verifying comment and CommentEx append.
                await Assert.That(GetComment(commentPart, CommentIDs.CommentID4)).IsNotNull();
                await Assert.That(GetCommentEx(commentPart, commentExPart, CommentIDs.CommentID4)).IsNotNull();

                // 2.5 Verifying comment and CommentEx append.
                await Assert.That(GetComment(commentPart, CommentIDs.CommentID5)).IsNotNull();
                await Assert.That(GetCommentEx(commentPart, commentExPart, CommentIDs.CommentID5)).IsNotNull();
                await Assert.That(GetCommentEx(commentPart, commentExPart, CommentIDs.CommentID4).ParaId.Value).IsEqualTo(GetCommentEx(commentPart, commentExPart, CommentIDs.CommentID5).ParaIdParent.Value);
            }
        }

        /// <summary>
        /// Delete Comment and CommentEx
        /// </summary>
        /// <param name="stream">Package stream</param>
        /// <param name="log">Logger</param>
        public static void DeleteElements(Stream stream)
        {
            using (var package = WordprocessingDocument.Open(stream, true))
            {
                foreach (var commentRangeStart in package.MainDocumentPart.Document.Descendants<CommentRangeStart>().Reverse())
                {
                    commentRangeStart.Remove();
                }

                foreach (var commentRangeEnd in package.MainDocumentPart.Document.Descendants<CommentRangeEnd>().Reverse())
                {
                    commentRangeEnd.Remove();
                }

                foreach (var commentReference in package.MainDocumentPart.Document.Descendants<CommentReference>().Reverse())
                {
                    commentReference.Ancestors<Run>().First().Remove();
                }

                package.MainDocumentPart.DeletePart(package.MainDocumentPart.WordprocessingCommentsPart);
                package.MainDocumentPart.DeletePart(package.MainDocumentPart.WordprocessingCommentsExPart);
            }
        }

        /// <summary>
        /// Verify Comment and CommentEx is deleted
        /// </summary>
        /// <param name="stream">Package stream</param>
        /// <param name="log">Logger</param>
        public static async Task VerifyDeletedElements(Stream stream)
        {
            using (var package = WordprocessingDocument.Open(stream, false))
            {
                await Assert.That(package.MainDocumentPart.WordprocessingCommentsPart).IsNull();
                await Assert.That(package.MainDocumentPart.WordprocessingCommentsExPart).IsNull();
                await Assert.That(package.MainDocumentPart.Document.Descendants<CommentRangeStart>()).IsEmpty();
                await Assert.That(package.MainDocumentPart.Document.Descendants<CommentRangeEnd>()).IsEmpty();
                await Assert.That(package.MainDocumentPart.Document.Descendants<CommentReference>()).IsEmpty();
            }
        }

        /// <summary>
        /// Comment object, Get support mothod.
        /// </summary>
        /// <param name="commentsPart">Target comment include commentsPart</param>
        /// <param name="commentID">Comment ID</param>
        /// <returns>Comment Object</returns>
        private static Comment GetComment(WordprocessingCommentsPart commentsPart, string commentID) => commentsPart.Comments.Descendants<Comment>().Where(e => e.Id == commentID).Single();

        /// <summary>
        /// CommentEx object, Get support mothod.
        /// </summary>
        /// <param name="commentsPart">Target comment include commentsPart</param>
        /// <param name="commentsExPart">Target comment include commentsExPart</param>
        /// <param name="commentID">Comment ID</param>
        /// <returns>CommentEx Object</returns>
        private static W15.CommentEx GetCommentEx(WordprocessingCommentsPart commentsPart, WordprocessingCommentsExPart commentsExPart, string commentID)
        {
            var comment = GetComment(commentsPart, commentID);
            var p = comment.Descendants<Paragraph>().First();
            var commentEx = commentsExPart.CommentsEx.Descendants<W15.CommentEx>().Where(e => e.ParaId.Value == p.ParagraphId.Value).Single();

            return commentEx;
        }
    }
}
