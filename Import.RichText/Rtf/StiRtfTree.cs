#region Copyright (C) 2003-2025 Stimulsoft
/*
{*******************************************************************}
{																	}
{	Stimulsoft Reports  											}
{																	}
{	Copyright (C) 2003-2025 Stimulsoft     							}
{	ALL RIGHTS RESERVED												}
{																	}
{	The entire contents of this file is protected by U.S. and		}
{	International Copyright Laws. Unauthorized reproduction,		}
{	reverse-engineering, and distribution of all or any portion of	}
{	the code contained in this file is strictly prohibited and may	}
{	result in severe civil and criminal penalties and will be		}
{	prosecuted to the maximum extent possible under the law.		}
{																	}
{	RESTRICTIONS													}
{																	}
{	THIS SOURCE CODE AND ALL RESULTING INTERMEDIATE FILES			}
{	ARE CONFIDENTIAL AND PROPRIETARY								}
{	TRADE SECRETS OF Stimulsoft										}
{																	}
{	CONSULT THE END USER LICENSE AGREEMENT FOR INFORMATION ON		}
{	ADDITIONAL RESTRICTIONS.										}
{																	}
{*******************************************************************}
*/
#endregion Copyright (C) 2003-2025 Stimulsoft

using System;
using System.IO;
using System.Text;
using System.Collections;

namespace Stimulsoft.Report.Import
{
	/// <summary>
	/// Summary description for StiRtfTree.
	/// </summary>
	public class StiRtfTree
    {
        #region Variables
        internal StiRtfTreeNode rootNode = null;
		private TextReader rtf;
		private StiRtfLex lex;
		private bool mergeSpecialCharacters;
        #endregion

        #region Structures
        public class StiRtfBandData
		{
			public StiRtfTreeNode start = null;
			public StiRtfTreeNode end = null;
			public bool isTableRow = false;
			public bool isIntbl = false;
			//the keyword of the header or footer group which holds the band ("header", "footerr"), null for the body
			public string pageBand = null;
        }
        #endregion

        #region Static properties
        private static Hashtable tokens = null;
        public static Hashtable TokensHash
        {
            get
            {
                if (tokens == null)
                {
                    //other threads must not see a partly filled table
                    var table = new Hashtable();
                    //header and info
                    table["fonttbl"] = 0;
                    table["filetbl"] = 0;
                    table["colortbl"] = 0;
                    table["stylesheet"] = 0;
                    table["listtables"] = 0;
                    table["revtbl"] = 0;
                    table["rsidtable"] = 0;
                    table["generator"] = 0;
                    table["info"] = 0;
                    //bands
                    table["paperh"] = 1;
                    table["paperw"] = 1;
                    table["margl"] = 1;
                    table["margr"] = 1;
                    table["margt"] = 1;
                    table["margb"] = 1;
                    table["sectd"] = 1;
                    table["trowd"] = 1;
                    table["pard"] = 1;
                    table["plain"] = 1;
                    table["viewkind"] = 1;
                    table["nowidctlpar"] = 1;
                    table["widowctrl"] = 1;
                    table["headery"] = 1;
                    table["footery"] = 1;

                    tokens = table;
                }
                return tokens;
            }
        }
        #endregion

        #region Methods.LoadRtfText
        public int LoadRtfText(string text)
		{
			int res = 0;
			rtf = new StringReader(text);
			lex = new StiRtfLex(rtf);
			res = ParseRtfTree();
			rtf.Close();
			return res;
        }

        private int ParseRtfTree()
		{
			int res = 0;
			int level = 0;
            int tokensCount = 0;
            int delayCount = 0;

			Encoding encoding = Encoding.Default;

			StiRtfTreeNode curNode = rootNode;
			StiRtfTreeNode newNode = null;

			StiRtfToken tok = lex.NextToken();

			while (tok.Type != StiRtfTokenType.Eof)
			{
                tokensCount++;
				switch (tok.Type)
				{
					case StiRtfTokenType.GroupStart:
						newNode = new StiRtfTreeNode(StiRtfNodeType.Group,"GROUP",false,0);
						curNode.AppendChild(newNode);
						curNode = newNode;
						level++;
						break;
					case StiRtfTokenType.GroupEnd:
						//an extra closing brace of a damaged file is skipped
						if (level == 0)
						{
							res = -1;
							break;
						}
						newNode = new StiRtfTreeNode(StiRtfNodeType.GroupEnd, "GROUPEND", false, 0);
						curNode.AppendChild(newNode);
						curNode = curNode.ParentNode;
                        //newNode = new StiRtfTreeNode(StiRtfNodeType.None, "NoneAfterGroup", false, 0);
                        //curNode.AppendChild(newNode);
						level--;
                        //show progress
                        if (delayCount == 0)
                        {
                            delayCount = 8;
                        }
                        else
                        {
                            delayCount--;
                        }
						break;
					case StiRtfTokenType.Keyword:
					case StiRtfTokenType.Control:
					case StiRtfTokenType.Text:
						if (mergeSpecialCharacters)
						{
							bool isText = tok.Type == StiRtfTokenType.Text || (tok.Type == StiRtfTokenType.Control && tok.Key == "'");
							if (curNode.LastChild != null && (curNode.LastChild.NodeType == StiRtfNodeType.Text && isText))
							{
								if (tok.Type == StiRtfTokenType.Text)
								{
									curNode.LastChild.NodeKey += tok.Key;
									break;
								}
								if (tok.Type == StiRtfTokenType.Control && tok.Key == "'")
								{
									curNode.LastChild.NodeKey += DecodeControlChar(tok.Parameter, encoding);
									break;
								}
							}
							else
							{
								if (tok.Type == StiRtfTokenType.Control && tok.Key == "'")
								{
									newNode = new StiRtfTreeNode(StiRtfNodeType.Text, DecodeControlChar(tok.Parameter, encoding), false, 0);
									curNode.AppendChild(newNode);
									break;
								}
							}
						}

						newNode = new StiRtfTreeNode(tok);
						curNode.AppendChild(newNode);

						if (mergeSpecialCharacters)
						{
							if (level == 1 && newNode.NodeType == StiRtfNodeType.Keyword && newNode.NodeKey == "ansicpg")
							{
								encoding = Encoding.GetEncoding(newNode.Parameter);
							}
						}

						break;
					default:
						res = -1;
						break;
				}
				tok = lex.NextToken();
			}

            //the groups of a truncated file are closed, the import relies on the closing nodes
            while (level > 0)
            {
                curNode.AppendChild(new StiRtfTreeNode(StiRtfNodeType.GroupEnd, "GROUPEND", false, 0));
                curNode = curNode.ParentNode;
                level--;
                res = -1;
            }

            rootNode.UpdateNodeIndex(true);
			return res;
        }

        private static string DecodeControlChar(int code, Encoding enc)
		{
			return enc.GetString(new byte[] {(byte)code});
        }
        #endregion

        #region Methods.ToStringEx
        public string ToStringEx()
        {
            return toStringInm(rootNode, 0, true);
        }

        private string toStringInm(StiRtfTreeNode curNode, int level, bool showNodeTypes)
        {
            StringBuilder res = new StringBuilder();
            StiRtfNodeCollection children = curNode.ChildNodes;
            for (int i = 0; i < level; i++)
                res.Append("  ");
            if (curNode.NodeType == StiRtfNodeType.Root)
                res.Append("ROOT\r\n");
            else if (curNode.NodeType == StiRtfNodeType.Group)
                res.Append("GROUP\r\n");
            else
            {
                if (showNodeTypes)
                {
                    res.Append(curNode.NodeType);
                    res.Append(": ");
                }
                res.Append(curNode.NodeKey);
                if (curNode.HasParameter)
                {
                    res.Append(" ");
                    res.Append(Convert.ToString(curNode.Parameter));
                }
                res.Append("\r\n");
            }
            foreach (StiRtfTreeNode node in children)
            {
                res.Append(toStringInm(node, level + 1, showNodeTypes));
            }
            return res.ToString();
        }
        #endregion

        #region Methods.ToText
        public string ToText()
        {
            StringBuilder res = new StringBuilder();
            //int headerLen = GetHeaderLength();
            int headerLen = 1;
            StiRtfTreeNode node = rootNode.ChildNodes[0].ChildNodes[headerLen];
            while (node != null)
            {
                if (node.NodeType == StiRtfNodeType.Text)
                {
                    res.Append(node.NodeKey);
                }
                if ((node.NodeType == StiRtfNodeType.Keyword) && (node.NodeKey == "par"))
                {
                    res.Append("\r\n");
                }
                node = node.NextFlateToken;
            }
            return res.ToString();
        }
        #endregion

        #region Methods.MoveFootnotes
        //the marks of the footnotes of a help source: the identifier of the topic, its title, keywords,
        //browse sequence, other keywords, a macro, a build tag, a window and a comment
        private const string HelpFootnoteMarks = "#$K+A!*>@";
        //the node which stands before the footnotes of a page. It is not a keyword of RTF,
        //so a document can not have it
        internal const string FootnotesKey = "#footnotes";
        private static bool IsKeyword(StiRtfTreeNode node, string key)
        {
            return node.NodeType == StiRtfNodeType.Keyword && node.NodeKey == key;
        }

        private static bool IsFootnote(StiRtfTreeNode group)
        {
            return group.NodeType == StiRtfNodeType.Group && group.ChildNodes.Count > 0 &&
                IsKeyword(group.ChildNodes[0], "footnote");
        }

        private static bool HasFootnoteMark(StiRtfTreeNode group)
        {
            foreach (StiRtfTreeNode child in group.ChildNodes)
            {
                if (IsKeyword(child, "chftn")) return true;
                if (child.NodeType == StiRtfNodeType.Group && HasFootnoteMark(child)) return true;
            }
            return false;
        }

        //The own mark of a footnote without a number: the first character of its text.
        private static char GetFootnoteMark(StiRtfTreeNode group)
        {
            foreach (StiRtfTreeNode child in group.ChildNodes)
            {
                if (child.NodeType == StiRtfNodeType.Text)
                {
                    string text = child.NodeKey.Trim();
                    if (text.Length == 0) continue;

                    //the mark stands alone, a word which starts with the same character is not a mark
                    bool isAlone = text.Length == 1 || char.IsWhiteSpace(text[1]);
                    return isAlone ? text[0] : '\0';
                }
                if (child.NodeType == StiRtfNodeType.Group)
                {
                    char mark = GetFootnoteMark(child);
                    if (mark != '\0' || HasText(child)) return mark;
                }
            }
            return '\0';
        }

        private static bool HasText(StiRtfTreeNode group)
        {
            foreach (StiRtfTreeNode child in group.ChildNodes)
            {
                if (child.NodeType == StiRtfNodeType.Text && child.NodeKey.Trim().Length > 0) return true;
                if (child.NodeType == StiRtfNodeType.Group && HasText(child)) return true;
            }
            return false;
        }

        //The sources of the help files of Windows keep the data of a topic in footnotes with their own
        //marks: "#" is the identifier of the topic, "$" is its title, "K" - its keywords, and so on.
        //They are not a text of the document. Such a source always has the identifiers of the topics.
        private static bool IsHelpSource(StiRtfTreeNode main)
        {
            StiRtfTreeNode node = main.NextFlateToken;
            while (node != null)
            {
                if (IsFootnote(node) && !HasFootnoteMark(node) && GetFootnoteMark(node) == '#') return true;
                node = node.NextFlateToken;
            }
            return false;
        }

        private static bool IsHelpFootnote(StiRtfTreeNode footnote)
        {
            if (HasFootnoteMark(footnote)) return false;

            char mark = char.ToUpperInvariant(GetFootnoteMark(footnote));
            return mark != '\0' && HelpFootnoteMarks.IndexOf(mark) >= 0;
        }

        //Removes the footnote with the data of the help and its mark, which stands in the text before it.
        private static void RemoveHelpFootnote(StiRtfTreeNode footnote)
        {
            char mark = GetFootnoteMark(footnote);
            StiRtfTreeNode previous = footnote.PreviousToken;
            if (previous != null && previous.NodeType == StiRtfNodeType.Text)
            {
                string text = previous.NodeKey.TrimEnd();
                if (text.Length > 0 && text[text.Length - 1] == mark)
                {
                    previous.NodeKey = text.Substring(0, text.Length - 1);
                }
            }
            footnote.RemoveThisToken();
        }

        //"chftn" stands for the number of the footnote: it becomes a text.
        private static void SetFootnoteMark(StiRtfTreeNode node, int number)
        {
            node.NodeType = StiRtfNodeType.Text;
            node.NodeKey = number.ToString();
            node.HasParameter = false;
        }

        private static void SetFootnoteMarks(StiRtfTreeNode group, int number)
        {
            foreach (StiRtfTreeNode child in group.ChildNodes)
            {
                if (IsKeyword(child, "chftn")) SetFootnoteMark(child, number);
                if (child.NodeType == StiRtfNodeType.Group) SetFootnoteMarks(child, number);
            }
        }

        //Puts the footnotes before the node, or at the end of the document when there is no node.
        //They stand in a group of their own: the format of the text around them is not changed.
        private void InsertFootnotes(ArrayList footnotes, StiRtfTreeNode before)
        {
            StiRtfTreeNode parent = before != null ? before.ParentNode : rootNode.ChildNodes[0];
            int position = before != null ? before.Index : parent.ChildNodes.Count;
            bool isClosed = position > 0 && parent.ChildNodes[position - 1].NodeType == StiRtfNodeType.GroupEnd;
            if (before == null && isClosed) position--;

            StiRtfTreeNode holder = new StiRtfTreeNode(StiRtfNodeType.Group, "GROUP", false, 0);
            //the last paragraph of the text is ended, the footnotes start with the default one
            bool isEnded = position > 0 && IsKeyword(parent.ChildNodes[position - 1], "par");
            if (!isEnded) holder.AppendChild(new StiRtfTreeNode(StiRtfNodeType.Keyword, "par", false, 0));
            holder.AppendChild(new StiRtfTreeNode(StiRtfNodeType.Keyword, FootnotesKey, false, 0));
            holder.AppendChild(new StiRtfTreeNode(StiRtfNodeType.Keyword, "pard", false, 0));
            foreach (StiRtfTreeNode footnote in footnotes)
            {
                //without its keyword the group is a usual text
                footnote.ChildNodes.RemoveRange(0, 1);
                footnote.UpdateNodeIndex(false);
                holder.AppendChild(footnote);
                holder.AppendChild(new StiRtfTreeNode(StiRtfNodeType.Keyword, "par", false, 0));
            }
            holder.AppendChild(new StiRtfTreeNode(StiRtfNodeType.GroupEnd, "GROUPEND", false, 0));
            holder.UpdateNodeIndex(false);

            holder.ParentNode = parent;
            parent.ChildNodes.Insert(position, holder);
            parent.UpdateNodeIndex(false);
        }

        //The footnotes get their numbers and become the last paragraphs of their page: the text before
        //the next break of a page or of a section, or the end of the document. "chftn" is the number
        //of the footnote, in the text and in the footnote itself.
        public void MoveFootnotes()
        {
            if (rootNode.ChildNodes.Count == 0) return;

            StiRtfTreeNode main = rootNode.ChildNodes[0];
            if (main.NodeType != StiRtfNodeType.Group) return;

            bool isHelpSource = IsHelpSource(main);
            ArrayList helpFootnotes = new ArrayList();
            //the footnotes of every page, and the break which ends this page
            ArrayList pages = new ArrayList();
            ArrayList breaks = new ArrayList();
            ArrayList footnotes = new ArrayList();
            int number = 0;
            bool hasMark = false;
            StiRtfTreeNode node = main.NextFlateToken;
            while (node != null)
            {
                if (isHelpSource && IsFootnote(node) && IsHelpFootnote(node))
                {
                    helpFootnotes.Add(node);
                    node = node.NextToken;
                    continue;
                }
                if (IsFootnote(node))
                {
                    //a footnote without its mark in the text takes the next number too
                    if (!hasMark && HasFootnoteMark(node)) number++;
                    hasMark = false;
                    SetFootnoteMarks(node, number);
                    footnotes.Add(node);
                    node = node.NextToken;
                    continue;
                }
                if (IsKeyword(node, "chftn"))
                {
                    number++;
                    hasMark = true;
                    SetFootnoteMark(node, number);
                }
                bool isBreak = IsKeyword(node, "page") || IsKeyword(node, "sect");
                if (isBreak && footnotes.Count > 0)
                {
                    pages.Add(footnotes);
                    breaks.Add(node);
                    footnotes = new ArrayList();
                }
                node = node.NextFlateToken;
            }
            if (footnotes.Count > 0)
            {
                pages.Add(footnotes);
                breaks.Add(null);
            }

            foreach (StiRtfTreeNode footnote in helpFootnotes)
            {
                RemoveHelpFootnote(footnote);
            }
            foreach (ArrayList page in pages)
            {
                foreach (StiRtfTreeNode footnote in page)
                {
                    footnote.RemoveThisToken();
                }
            }
            for (int index = 0; index < pages.Count; index++)
            {
                InsertFootnotes((ArrayList)pages[index], (StiRtfTreeNode)breaks[index]);
            }
        }
        #endregion

        #region Methods.GetBandsData
        //The starred group "nesttableprops" is the definition of a row of a nested table.
        internal static bool IsNestedRowDefinition(StiRtfTreeNode group)
        {
            if (group.NodeType != StiRtfNodeType.Group || group.ChildNodes.Count < 2) return false;

            StiRtfTreeNode first = group.ChildNodes[0];
            StiRtfTreeNode second = group.ChildNodes[1];
            return first.NodeType == StiRtfNodeType.Control && first.NodeKey == "*" &&
                second.NodeType == StiRtfNodeType.Keyword && second.NodeKey == "nesttableprops";
        }

        //The group of a header or of a footer of the page, with all their kinds: for the left, right and first pages.
        private static bool IsPageBandGroup(StiRtfTreeNode group)
        {
            if (group == null || group.NodeType != StiRtfNodeType.Group) return false;

            StiRtfTreeNode first = group.ChildNodes[0];
            if (first.NodeType != StiRtfNodeType.Keyword) return false;

            switch (first.NodeKey)
            {
                case "header":
                case "headerl":
                case "headerr":
                case "headerf":
                case "footer":
                case "footerl":
                case "footerr":
                case "footerf":
                    return true;

                default:
                    return false;
            }
        }

        private static string GetPageBand(StiRtfTreeNode node)
        {
            while (node != null)
            {
                if (IsPageBandGroup(node)) return node.ChildNodes[0].NodeKey;
                node = node.ParentNode;
            }
            return null;
        }

        private static bool IsInNestedRowDefinition(StiRtfTreeNode node)
        {
            StiRtfTreeNode parent = node.ParentNode;
            while (parent != null)
            {
                if (IsNestedRowDefinition(parent)) return true;
                parent = parent.ParentNode;
            }
            return false;
        }
        private static bool IsHeaderGroup(StiRtfTreeNode group)
        {
            StiRtfTreeNode node = group.ChildNodes[0];
            if (node.NodeType == StiRtfNodeType.Control) return node.NodeKey == "*";

            return node.NodeType == StiRtfNodeType.Keyword &&
                TokensHash.ContainsKey(node.NodeKey) && (int)TokensHash[node.NodeKey] == 0;
        }

        //The tokens which make a text band of their own: a text, the end of a paragraph, a picture.
        private static bool IsContentToken(StiRtfTreeNode node)
        {
            if (node.NodeType == StiRtfNodeType.Text) return node.NodeKey.Trim().Length > 0;
            if (node.NodeType == StiRtfNodeType.Control) return node.NodeKey == "'";
            if (node.NodeType != StiRtfNodeType.Keyword) return false;

            switch (node.NodeKey)
            {
                case "par":
                case "page":
                case "sect":
                case "line":
                case "tab":
                case "u":
                case "pict":
                case "object":
                case "field":
                    return true;

                default:
                    return false;
            }
        }

        //Writers put keywords between the end of a row and the definition of the next one: "pard", "itap0",
        //"ltrrow". They are not a text between two tables: as a band of their own they cut the table into
        //rows, and the cells which are merged in a column lose each other.
        private static bool IsRowGap(ArrayList bandsList, StiRtfTreeNode start, StiRtfTreeNode end)
        {
            if (bandsList.Count == 0) return false;

            StiRtfBandData previous = (StiRtfBandData)bandsList[bandsList.Count - 1];
            if (!previous.isTableRow || previous.pageBand != GetPageBand(end)) return false;

            StiRtfTreeNode node = start;
            while (node != null)
            {
                if (IsContentToken(node)) return false;
                if (node == end) return true;

                node = node.NextFlateToken;
            }
            return false;
        }

        public ArrayList GetBandsData()
		{
			StiRtfNodeCollection main = rootNode.ChildNodes[0].ChildNodes;
			StiRtfTreeNode lastRootNode = rootNode.ChildNodes[0].LastChild;

            #region Skip header and info
            //a file without groups of the header has no header, its text starts at once
            int pos = 0;
            //find last group in header or info
            while (pos < main.Count)
            {
                if (main[pos].NodeType == StiRtfNodeType.Group)
                {
                    //a group with the text of the document ends the header
                    if (!IsHeaderGroup(main[pos])) break;
                    pos++;
                }
                else
                {
                    //find next group
                    int pos2 = pos;
                    while ((pos2 < main.Count) && (main[pos2].NodeType != StiRtfNodeType.Group))
                    {
                        if ((main[pos2].NodeType == StiRtfNodeType.Keyword) &&
                            (TokensHash.ContainsKey(main[pos2].NodeKey)) && ((int)TokensHash[main[pos2].NodeKey] == 1))
                        {
                            pos = pos2;
                            pos2 = main.Count;  //for break loop
                            break;
                        }
                        //the text of the document has started: a starred group after it is not a header,
                        //and the text before the group is not a part of the header
                        if (IsContentToken(main[pos2]))
                        {
                            pos2 = main.Count;
                            break;
                        }
                        pos2++;
                    }
                    //check for header or info
                    if (pos2 < main.Count)
                    {
                        if (IsHeaderGroup(main[pos2]))
                        {
                            pos = pos2;
                            pos++;
                            continue;
                        }
                    }
                    break;
                }
            }
            #endregion

			ArrayList bandsList = new ArrayList();
			if (pos >= main.Count) return bandsList;

			StiRtfTreeNode node = main[pos];
			StiRtfTreeNode lastNode = null;
			StiRtfBandData data = null;

			while ((node != null) && (node != lastRootNode))
			{
				data = new StiRtfBandData();
				data.start = node;
				bool tableFounded = false;
				//the paragraph of the current token: where it starts and the token before it
				StiRtfTreeNode paragraphStart = node;
				StiRtfTreeNode paragraphPrevious = lastNode;
				//a paragraph without "pard" takes the "intbl" of the previous one, so it may be a part of a row
				bool isPlainParagraph = false;

				while ((node != null) && (node != lastRootNode))
				{
					//a header or a footer is a band of its own: the text before it ends here
					if (IsPageBandGroup(node) && (node != data.start)) break;
					if ((node.NodeType == StiRtfNodeType.Keyword) && (node.NodeKey == "page") && (node != data.start)) break;
					if ((node.NodeType == StiRtfNodeType.Keyword) && (node.NodeKey == "sect") && (node != data.start)) break;
					//the "trowd" of a nested table stands inside a row of the outer table and doesn't start a new one
					if ((node.NodeType == StiRtfNodeType.Keyword) && (node.NodeKey == "trowd") &&
						!IsInNestedRowDefinition(node))
					{
						tableFounded = true;
						break;
					}
					if ((node.NodeType == StiRtfNodeType.Keyword) && (node.NodeKey == "intbl"))
					{
						//a row without a definition starts with its paragraph: the text before it is not in a cell
						//the groups which are closed after the "par" belong to the text before the row
						while (paragraphStart != node && paragraphStart.NodeType == StiRtfNodeType.GroupEnd)
						{
							paragraphPrevious = paragraphStart;
							paragraphStart = paragraphStart.NextFlateToken;
						}
						node = paragraphStart;
						lastNode = paragraphPrevious;
						tableFounded = true;
						break;
					}
						lastNode = node;
						node = node.NextFlateToken;
						bool isKeyword = lastNode.NodeType == StiRtfNodeType.Keyword;
						if (isKeyword && (lastNode.NodeKey == "pard")) isPlainParagraph = true;
						//a break of a page is not a part of a row: the row starts after it
						bool isBreak = isKeyword && (lastNode.NodeKey == "page" || lastNode.NodeKey == "sect");
						if (isBreak || (isKeyword && (lastNode.NodeKey == "par") && isPlainParagraph))
						{
							paragraphStart = node;
							paragraphPrevious = lastNode;
						}
						//and the text after it starts a new band
						bool isGroupEnd = lastNode.NodeType == StiRtfNodeType.GroupEnd;
						if (isGroupEnd && IsPageBandGroup(lastNode.ParentNode)) break;
				}
				if (tableFounded && (node != data.start) && IsRowGap(bandsList, data.start, lastNode))
				{
					//the keywords between two rows stay with the first of them, the table goes on
					((StiRtfBandData)bandsList[bandsList.Count - 1]).end = lastNode;
				}
				else if (node != data.start)
				{
						data.end = lastNode;
						data.isTableRow = false;
						data.pageBand = GetPageBand(lastNode);
						bandsList.Add(data);
				}

				if ((tableFounded) && (node != null) && (node != lastRootNode))
				{
					data = new StiRtfBandData();
					data.start = node;
					data.isTableRow = true;
					if ((node.NodeType == StiRtfNodeType.Keyword) && (node.NodeKey == "trowd"))
					{
						node = node.NextFlateToken;
					}
					else
					{
						data.isIntbl = true;
					}

					while ((node != null) && (node != lastRootNode))
					{
						if ((node.NodeType == StiRtfNodeType.Keyword) && (node.NodeKey == "row"))
						{
							data.pageBand = GetPageBand(node);
							node = node.NextFlateToken;
							break;
						}
                        //if ((node.NodeType == StiRtfNodeType.Keyword) && (node.NodeKey == "trowd")) break;
						lastNode = node;
						node = node.NextFlateToken;
					}
					while ((node != null) && (node != lastRootNode) && !IsPageBandGroup(node) &&
						((node.NodeType == StiRtfNodeType.Group) || (node.NodeType == StiRtfNodeType.GroupEnd)))
					{
						lastNode = node;
						node = node.NextFlateToken;
					}
					data.end = lastNode;
                    //if ((node.NodeType == StiRtfNodeType.Keyword) && (node.NodeKey == "trowd"))
                    //{
                    //    data.end = node;	//
                    //}
					bandsList.Add(data);
                }
			}

			return bandsList;
        }
        #endregion

        public StiRtfTree()
        {
            rootNode = new StiRtfTreeNode(StiRtfNodeType.Root, "ROOT", false, 0);
            mergeSpecialCharacters = false;
        }

    }
}
