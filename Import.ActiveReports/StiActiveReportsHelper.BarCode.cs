#region Copyright (C) 2003-2026 Stimulsoft
/*
{*******************************************************************}
{																	}
{	Stimulsoft Reports  											}
{																	}
{	Copyright (C) 2003-2026 Stimulsoft     							}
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
#endregion Copyright (C) 2003-2026 Stimulsoft

using System;
using System.Drawing;
using System.Xml;
using Stimulsoft.Report;
using Stimulsoft.Report.BarCodes;
using Stimulsoft.Report.Components;

namespace Stimulsoft.Report.Import
{
    public partial class StiActiveReportsHelper
    {
        #region AR.Barcode
        private StiComponent ProcessARBarcode(XmlNode baseNode, StiReport report, StiPage page, StiBand band)
        {
            var component = new StiBarCode();
            component.AutoScale = true;
            component.ShowLabelText = false;
            component.BarCodeType = CreateBarCodeType(baseNode.Attributes["BarStyle"]?.Value, baseNode);

            var fontName = baseNode.Attributes["Font"]?.Value;
            var fontSize = baseNode.Attributes["FontSize"]?.Value;
            if (!string.IsNullOrEmpty(fontName) || !string.IsNullOrEmpty(fontSize))
            {
                component.Font = new Font(
                    string.IsNullOrEmpty(fontName) ? "Arial" : fontName,
                    string.IsNullOrEmpty(fontSize) ? 8 : (float)ParseDouble(fontSize));
            }

            var dataField = baseNode.Attributes["DataField"]?.Value;
            var text = baseNode.Attributes["Text"]?.Value ?? string.Empty;
            component.Code = new StiBarCodeExpression(string.IsNullOrEmpty(dataField)
                ? text
                : "{" + ConvertExpression(dataField, report) + "}");

            foreach (XmlNode node in baseNode.Attributes)
            {
                switch (node.Name)
                {
                    case "CaptionPos":
                        component.ShowLabelText = node.Value == "1" || node.Value == "2";
                        break;

                    case "BackColor":
                        component.BackColor = ParseColor(node);
                        break;

                    case "ForeColor":
                        component.ForeColor = ParseColor(node);
                        break;

                    // The settings of the symbologies that the bar code does not use and the size, which
                    // the bar code takes from the control.
                    case "BarStyle":
                    case "Font":
                    case "FontSize":
                    case "Text":
                    case "DataField":
                    case "AutoSize":
                    case "CODE128":
                    case "QRCode":
                    case "PDF417":
                    case "MicroPDF417":
                    case "DataMatrix":
                    case "MicroQRCode":
                    case "SupplementText":
                    case "SupplementCaptionPos":
                    case "SupplementSpacing":
                    case "GS1CompositeType":
                    case "GS1CompositeValue":
                        break;

                    default:
                        if (!ProcessCommonControlProperties(node, component))
                            ThrowError(baseNode.Attributes["Type"].Value, "#" + node.Name);
                        break;
                }
            }

            return component;
        }

        /// <summary>
        /// The type of a bar code by the number of the style of ActiveReports; without the style it is
        /// ANSI 3 of 9. A symbology the engine does not have becomes Code 128 with a message.
        /// </summary>
        private StiBarCodeTypeService CreateBarCodeType(string barStyle, XmlNode baseNode)
        {
            switch (barStyle ?? "1")
            {
                case "1":
                case "6":
                    return new StiCode39BarCodeType();

                case "2":
                case "7":
                    return new StiCode39ExtBarCodeType();

                case "3":
                    return new StiStandard2of5BarCodeType();

                case "4":
                    return new StiInterleaved2of5BarCodeType();

                case "8":
                    return new StiCode128aBarCodeType();

                case "9":
                    return new StiCode128bBarCodeType();

                case "10":
                    return new StiCode128cBarCodeType();

                case "11":
                    return new StiCode128AutoBarCodeType();

                case "12":
                    return new StiCode93BarCodeType();

                case "13":
                    return new StiCode93ExtBarCodeType();

                case "14":
                    return new StiMsiBarCodeType();

                case "15":
                    return new StiPostnetBarCodeType();

                case "16":
                    return new StiCodabarBarCodeType();

                case "17":
                    return new StiEAN8BarCodeType();

                case "18":
                    return new StiEAN13BarCodeType();

                case "19":
                    return new StiUpcABarCodeType();

                case "20":
                case "21":
                    return new StiUpcEBarCodeType();

                case "22":
                    return new StiRoyalMail4StateBarCodeType();

                case "23":
                case "28":
                    return new StiEAN128AutoBarCodeType();

                case "24":
                    return new StiQRCodeBarCodeType();

                case "27":
                    return new StiPdf417BarCodeType();

                case "36":
                    return new StiDataMatrixBarCodeType();

                case "38":
                    return new StiMicroQRCodeBarCodeType();

                case "39":
                    return new StiMaxicodeBarCodeType();

                case "40":
                    return new StiGS1QRCodeBarCodeType();

                case "41":
                    return new StiGS1DataMatrixBarCodeType();

                case "42":
                    return new StiAztecBarCodeType();

                case "64":
                    return new StiIntelligentMail4StateBarCodeType();

                case "65":
                    return new StiITF14BarCodeType();

                case "66":
                    return new StiCode11BarCodeType();

                case "67":
                    return new StiSSCC18BarCodeType();

                case "69":
                    return new StiPharmacodeBarCodeType();

                case "73":
                    return new StiIsbn10BarCodeType();

                default:
                    ThrowError(null, null, $"The bar code '{baseNode.Attributes["Name"]?.Value}' has the style " +
                        $"{barStyle} that is not supported, Code 128 is used instead.");
                    return new StiCode128AutoBarCodeType();
            }
        }
        #endregion
    }
}
