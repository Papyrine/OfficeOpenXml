// Copyright (c) Microsoft. All rights reserved.
// Licensed under the MIT license. See LICENSE file in the project root for full license information.

using System;
using System.Collections.Generic;
using System.IO;
using System.Linq;
using DocumentFormat.OpenXml.Packaging;
using DocumentFormat.OpenXml.Presentation;
using P15 = DocumentFormat.OpenXml.Office2013.PowerPoint;

namespace DocumentFormat.OpenXml.Tests.ThreadingInfo
{
    public class TestEntities
    {
        #region Setting values
        private readonly int timeZoneBiasValue = 60;
        #endregion

        #region Property

        /// <summary>
        /// URI attribute value of PresentationExtension.(Parent of P15.ThreadingInfo element)
        /// </summary>
        private string ThreadingInfoExtUri { get; set; }
        #endregion

        /// <summary>
        /// Constructor
        /// Get URI attribute value of CommentExtension
        /// </summary>
        public TestEntities(Stream stream)
        {
            using (var package = PresentationDocument.Open(stream, false))
            {
                // Get Extension Uri value
                var comment = GetComment(package.PresentationPart.SlideParts, 1);
                var threadingInfo = comment.CommentExtensionList.Descendants<P15.ThreadingInfo>().Single();
                var commentExtension = (CommentExtension)threadingInfo.Parent;
                ThreadingInfoExtUri = commentExtension.Uri;

                if (string.IsNullOrEmpty(ThreadingInfoExtUri))
                {
                    throw new Exception("Uri attribute value in Extension element is not set.");
                }
            }
        }

        /// <summary>
        /// Editing ThreadingInfo element
        /// </summary>
        internal void EditElements(Stream stream)
        {
            using (var package = PresentationDocument.Open(stream, true))
            {
                var comment = GetComment(package.PresentationPart.SlideParts, 1);
                var threadingInfo = comment.CommentExtensionList.Descendants<P15.ThreadingInfo>().Single();
                threadingInfo.TimeZoneBias.Value = timeZoneBiasValue;

                Console.WriteLine("Edited ThreadingInfo value.");
            }
        }

        /// <summary>
        /// Verifying the ThreadingInfo element the existence
        /// </summary>
        internal async Task VerifyElements(Stream stream)
        {
            using (var package = PresentationDocument.Open(stream, false))
            {
                var comment = GetComment(package.PresentationPart.SlideParts, 1);
                var threadingInfo = comment.CommentExtensionList.Descendants<P15.ThreadingInfo>().Single();

                await Assert.That(threadingInfo.TimeZoneBias.Value).IsEqualTo(timeZoneBiasValue);
            }
        }

        /// <summary>
        /// Deleting ThreadingInfo element
        /// </summary>
        internal void DeleteElements(Stream stream)
        {
            using (var package = PresentationDocument.Open(stream, true))
            {
                var comment = GetComment(package.PresentationPart.SlideParts, 1);
                var commentExtension = comment.CommentExtensionList.Descendants<CommentExtension>().Where(e => e.Uri == ThreadingInfoExtUri).Single();
                var threadingInfo = commentExtension.Descendants<P15.ThreadingInfo>().Single();

                threadingInfo.Remove();
                Console.WriteLine("Deleted ThreadingInfo element.");

                commentExtension.Remove();
                Console.WriteLine("Deleted ThreadingInfo extension element.");
            }
        }

        /// <summary>
        /// Verifying the ThreadingInfo element the deleting
        /// </summary>
        internal async Task VerifyDeleteElements(Stream stream)
        {
            using (var package = PresentationDocument.Open(stream, false))
            {
                var comment = GetComment(package.PresentationPart.SlideParts, 1);

                var threadingInfoExtCount = comment.CommentExtensionList.Descendants<CommentExtension>().Where(e => e.Uri == ThreadingInfoExtUri).Count();
                await Assert.That(threadingInfoExtCount).IsEqualTo(0);

                var threadingInfoCount = comment.CommentExtensionList.Descendants<P15.ThreadingInfo>().Count();
                await Assert.That(threadingInfoCount).IsEqualTo(0);
            }
        }

        /// <summary>
        /// Append the ThreadingInfo element
        /// </summary>
        internal void AddElements(Stream stream)
        {
            using (var package = PresentationDocument.Open(stream, true))
            {
                var comment = GetComment(package.PresentationPart.SlideParts, 1);
                var commentExtension = new CommentExtension() { Uri = ThreadingInfoExtUri };
                var threadingInfo = new P15.ThreadingInfo() { TimeZoneBias = timeZoneBiasValue };
                commentExtension.AppendChild<P15.ThreadingInfo>(threadingInfo);
                comment.CommentExtensionList.AppendChild<CommentExtension>(commentExtension);

                Console.WriteLine("Added ThreadingInfo element.");
            }
        }

        /// <summary>
        /// Verifying the workbookPr element the appending
        /// </summary>
        internal async Task VerifyAddElements(Stream stream)
        {
            using (var package = PresentationDocument.Open(stream, false))
            {
                var comment = GetComment(package.PresentationPart.SlideParts, 1);

                var threadingInfoExtCount = comment.CommentExtensionList.Descendants<CommentExtension>().Where(e => e.Uri == ThreadingInfoExtUri).Count();
                await Assert.That(threadingInfoExtCount).IsEqualTo(1);

                var threadingInfoCount = comment.CommentExtensionList.Descendants<P15.ThreadingInfo>().Count();
                await Assert.That(threadingInfoCount).IsEqualTo(1);
            }
        }

        /// <summary>
        /// Get Comment class instance
        /// </summary>
        /// <param name="slideParts">slideParts</param>
        /// <param name="commentId">comment Id</param>
        /// <returns>Comment</returns>
        private Comment GetComment(IEnumerable<SlidePart> slideParts, int commentId)
        {
            Comment returnComment = null;

            foreach (var slidePart in slideParts)
            {
                foreach (Comment comment in slidePart.SlideCommentsPart.CommentList)
                {
                    if (comment.Index == commentId)
                    {
                        returnComment = comment;
                        break;
                    }
                }
            }

            return returnComment;
        }
    }
}
