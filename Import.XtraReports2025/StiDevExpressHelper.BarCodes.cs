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

using Stimulsoft.Base.Drawing;
using Stimulsoft.Report.BarCodes;
using Stimulsoft.Report.Components;
using System;
using System.Globalization;
using System.Xml;

namespace Stimulsoft.Report.Import
{
    /// <summary>
    /// The bar codes: the symbology with its settings, the size of a module, the text, the alignment.
    /// </summary>
    public partial class StiDevExpressHelper
    {
        #region Methods.BarCodes
        private static StiBarCodeTypeService CreateCode128Type(string name, string characterSet)
        {
            var isEan = name == "EAN128";

            switch (characterSet)
            {
                case "CharsetA":
                    return isEan ? (StiBarCodeTypeService)new StiEAN128aBarCodeType() : new StiCode128aBarCodeType();

                case "CharsetB":
                    return isEan ? (StiBarCodeTypeService)new StiEAN128bBarCodeType() : new StiCode128bBarCodeType();

                case "CharsetC":
                    return isEan ? (StiBarCodeTypeService)new StiEAN128cBarCodeType() : new StiCode128cBarCodeType();

                default:
                    if (isEan)
                        return new StiEAN128AutoBarCodeType();

                    return new StiCode128AutoBarCodeType();
            }
        }

        private static StiBarCodeTypeService CreateCode39Type(XmlNode node, bool isExtended)
        {
            var type = isExtended ? new StiCode39ExtBarCodeType() : new StiCode39BarCodeType();

            if (IsFalse(node, "CalcCheckSum"))
                type.CheckSum = StiCheckSum.No;

            float ratio;
            if (float.TryParse(node.Attributes["WideNarrowRatio"]?.Value, NumberStyles.Float,
                CultureInfo.InvariantCulture, out ratio))
                type.Ratio = ratio;

            return type;
        }

        private static StiBarCodeTypeService CreateQRCodeType(XmlNode node, bool isGS1)
        {
            var type = isGS1 ? new StiGS1QRCodeBarCodeType() : new StiQRCodeBarCodeType();

            switch (node.Attributes["ErrorCorrectionLevel"]?.Value)
            {
                case "M":
                    type.ErrorCorrectionLevel = StiQRCodeErrorCorrectionLevel.Level2;
                    break;

                case "Q":
                    type.ErrorCorrectionLevel = StiQRCodeErrorCorrectionLevel.Level3;
                    break;

                case "H":
                    type.ErrorCorrectionLevel = StiQRCodeErrorCorrectionLevel.Level4;
                    break;

                default:
                    type.ErrorCorrectionLevel = StiQRCodeErrorCorrectionLevel.Level1;
                    break;
            }

            // "Version5" is the size of the matrix
            var version = node.Attributes["Version"]?.Value ?? string.Empty;
            StiQRCodeSize size;

            if (version.StartsWith("Version", StringComparison.Ordinal) &&
                Enum.TryParse("v" + version.Substring(7), out size))
                type.MatrixSize = size;

            return type;
        }

        private static StiBarCodeTypeService CreatePdf417Type(XmlNode node)
        {
            var type = new StiPdf417BarCodeType();
            int count;

            if (int.TryParse(node.Attributes["Columns"]?.Value, out count) && count > 0)
            {
                type.AutoDataColumns = false;
                type.DataColumns = count;
            }

            if (int.TryParse(node.Attributes["Rows"]?.Value, out count) && count > 0)
            {
                type.AutoDataRows = false;
                type.DataRows = count;
            }

            return type;
        }

        /// <summary>
        /// Returns the type of a bar code for a symbology of DevExpress. A symbology which the engine does not
        /// have gets the nearest one, or Code 128, with a message in the log.
        /// </summary>
        private StiBarCodeTypeService CreateBarCodeType(XmlNode symbologyNode, string owner)
        {
            var name = symbologyNode?.Attributes["Name"]?.Value ?? "Code128";

            switch (name)
            {
                case "Code128":
                case "EAN128":
                    return CreateCode128Type(name, symbologyNode?.Attributes["CharacterSet"]?.Value);

                case "Code39":
                    return CreateCode39Type(symbologyNode, isExtended: false);

                case "Code39Extended":
                    return CreateCode39Type(symbologyNode, isExtended: true);

                case "QRCode":
                case "QRCodeEPC":
                    return CreateQRCodeType(symbologyNode, isGS1: false);

                case "QRCodeGS1":
                    return CreateQRCodeType(symbologyNode, isGS1: true);

                case "MicroQRCode":
                    return new StiMicroQRCodeBarCodeType();

                case "AztecCode":
                    return new StiAztecBarCodeType();

                case "PDF417":
                    return CreatePdf417Type(symbologyNode);

                case "DataMatrix":
                    return new StiDataMatrixBarCodeType();

                case "DataMatrixGS1":
                    return new StiGS1DataMatrixBarCodeType();

                case "Code93":
                    return new StiCode93BarCodeType();

                case "Code93Extended":
                    return new StiCode93ExtBarCodeType();

                case "Code11":
                    return new StiCode11BarCodeType();

                case "CodeMSI":
                    return new StiMsiBarCodeType();

                case "Codabar":
                    return new StiCodabarBarCodeType();

                case "EAN8":
                    return new StiEAN8BarCodeType();

                case "EAN13":
                    return new StiEAN13BarCodeType();

                case "UPCA":
                    return new StiUpcABarCodeType();

                case "UPCE0":
                case "UPCE1":
                    return new StiUpcEBarCodeType();

                case "UPCSupplemental2":
                case "UPCSupplement2":
                    return new StiUpcSup2BarCodeType();

                case "UPCSupplemental5":
                case "UPCSupplement5":
                    return new StiUpcSup5BarCodeType();

                case "ITF14":
                    return new StiITF14BarCodeType();

                case "SSCC":
                    return new StiSSCC18BarCodeType();

                case "Interleaved2of5":
                    return new StiInterleaved2of5BarCodeType();

                case "Industrial2of5":
                case "Matrix2of5":
                    return new StiStandard2of5BarCodeType();

                case "IntelligentMail":
                    return new StiIntelligentMail4StateBarCodeType();

                case "Pharmacode":
                    return new StiPharmacodeBarCodeType();

                case "Postnet":
                    return new StiPostnetBarCodeType();

                // the codes of Deutsche Post are Interleaved 2 of 5 with their own check digit
                case "DeutschePostIdentcode":
                case "DeutschePostLeitcode":
                    errorList.Add($"The symbology '{name}' of the bar code '{owner}' is imported as " +
                        "Interleaved 2 of 5.");
                    return new StiInterleaved2of5BarCodeType();

                default:
                    errorList.Add($"The symbology '{name}' of the bar code '{owner}' is not supported, " +
                        "Code 128 is used.");
                    return new StiCode128AutoBarCodeType();
            }
        }

        /// <summary>
        /// The properties of a bar code control: the text under the bars, the size of a module, the place of
        /// the bar code in its bounds, the rotation.
        /// </summary>
        private void SetBarCodeProperties(XmlNode node, StiBarCode barCode)
        {
            if (IsFalse(node, "ShowText"))
                barCode.ShowLabelText = false;

            // the module is set in the units of the report, the engine counts it in thousandths of an inch
            float module;
            if (IsTrue(node, "AutoModule"))
            {
                barCode.AutoScale = true;
            }
            else if (float.TryParse(node.Attributes["Module"]?.Value, NumberStyles.Float, CultureInfo.InvariantCulture,
                out module) && module > 0)
            {
                barCode.BarCodeType.Module = (float)(ToHi(reportUnit, node.Attributes["Module"].Value) * 10);
            }

            var alignment = node.Attributes["Alignment"]?.Value;
            if (!string.IsNullOrEmpty(alignment))
            {
                HorizontalAlignment(barCode, alignment);
                VerticalAlignment(barCode, alignment);
            }

            switch (node.Attributes["BarCodeOrientation"]?.Value)
            {
                case "RotateLeft":
                    barCode.Angle = StiAngle.Angle90;
                    break;

                case "UpsideDown":
                    barCode.Angle = StiAngle.Angle180;
                    break;

                case "RotateRight":
                    barCode.Angle = StiAngle.Angle270;
                    break;
            }
        }
        #endregion
    }
}
