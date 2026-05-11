/**
 * @license
 * SPDX-License-Identifier: Apache-2.0
 */

import React, { useState, useCallback, useRef } from 'react';
import { GoogleGenAI } from "@google/genai";
import { FileUp, FileText, Download, CheckCircle2, AlertCircle, Loader2 } from 'lucide-react';
import { motion, AnimatePresence } from 'motion/react';
import { Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType } from 'docx';
import { saveAs } from 'file-saver';
import JSZip from 'jszip';

// Initialize Gemini
const ai = new GoogleGenAI({ apiKey: process.env.GEMINI_API_KEY });

type ProcessStatus = 'idle' | 'uploading' | 'processing' | 'generating' | 'completed' | 'error';

export default function App() {
  const [file, setFile] = useState<File | null>(null);
  const [status, setStatus] = useState<ProcessStatus>('idle');
  const [progress, setProgress] = useState<number>(0);
  const [exportFormat, setExportFormat] = useState<'docx' | 'idml'>('docx');
  const [errorMessage, setErrorMessage] = useState<string | null>(null);
  const [extractedText, setExtractedText] = useState<string>('');
  const fileInputRef = useRef<HTMLInputElement>(null);

  const handleFileChange = (e: React.ChangeEvent<HTMLInputElement>) => {
    const selectedFile = e.target.files?.[0];
    if (selectedFile && selectedFile.type === 'application/pdf') {
      setFile(selectedFile);
      setErrorMessage(null);
    } else if (selectedFile) {
      setErrorMessage('Please upload a valid PDF file.');
    }
  };

  const processFile = async () => {
    if (!file) return;

    try {
      setStatus('uploading');
      setProgress(10);
      
      // Convert file to base64
      const reader = new FileReader();
      const base64Promise = new Promise<string>((resolve) => {
        reader.onload = () => {
          const base64String = (reader.result as string).split(',')[1];
          resolve(base64String);
        };
        reader.readAsDataURL(file);
      });

      const base64Data = await base64Promise;
      setProgress(30);

      setStatus('processing');
      // Simulate gradual progress increase for AI processing as it's a single long call
      const progressInterval = setInterval(() => {
        setProgress(prev => {
          if (prev < 85) return prev + Math.random() * 5;
          return prev;
        });
      }, 1000);

      // Call Gemini for OCR and Extraction
      const response = await ai.models.generateContent({
        model: 'gemini-3.1-pro-preview', // High-precision model
        contents: [
          {
            parts: [
              {
                inlineData: {
                  mimeType: 'application/pdf',
                  data: base64Data,
                },
              },
              {
                text: `You are a high-precision OCR and document formatting expert. 
          Extract all text from the provided PDF. 
          The text contains a mix of Marathi (Devanagari) and English.
          Maintain the original formatting (headings, lists, bold text, alignments, etc.) precisely.
          
          Use these custom XML-like tags for formatting (do NOT use Markdown):
          - <H1>text</H1> for main headings
          - <H2>text</H2> for secondary headings
          - <B>text</B> for bold text
          - <I>text</I> for italic text
          - <LI>text</LI> for bullet points
          - <ALIGN:CENTER>text</ALIGN> for centered text
          - <ALIGN:RIGHT>text</ALIGN> for right-aligned text
          
          Maintain paragraph breaks exactly as in the document.
          Do not include any introductory or concluding text. Just provide the extracted content using these tags.
          Ensure there are NO spelling mistakes in Marathi or English.`,
              },
            ],
          },
        ],
      });

      const resultText = response.text || '';

      clearInterval(progressInterval);
      setProgress(90);

      if (!resultText) throw new Error('Failed to extract text from PDF.');
      
      setStatus('generating');
      setProgress(95);

      setExtractedText(resultText);

      // Generate selected file
      if (exportFormat === 'docx') {
        await generateDocx(resultText);
      } else {
        await generateIdml(resultText);
      }

      setProgress(100);
      setStatus('completed');
    } catch (error) {
      console.error('Error processing PDF:', error);
      setErrorMessage(error instanceof Error ? error.message : 'An unexpected error occurred.');
      setStatus('error');
    }
  };

  const generateDocx = async (taggedText: string) => {
    // Parser for custom tags
    const paragraphsRaw = taggedText.split('\n');
    const children: any[] = [];

    const fontName = 'Inter';

    paragraphsRaw.forEach((line) => {
      const trimmed = line.trim();
      if (!trimmed) {
        children.push(new Paragraph({ spacing: { after: 100 } }));
        return;
      }

      let alignment = AlignmentType.LEFT;
      let heading: any = undefined;
      let isListItem = false;
      
      let processedLine = trimmed;

      // Handle Alignment (Global for paragraph)
      if (processedLine.includes('<ALIGN:CENTER>')) {
        alignment = AlignmentType.CENTER;
        processedLine = processedLine.replace(/<ALIGN:CENTER>|<\/ALIGN>/g, '');
      } else if (processedLine.includes('<ALIGN:RIGHT>')) {
        alignment = AlignmentType.RIGHT;
        processedLine = processedLine.replace(/<ALIGN:RIGHT>|<\/ALIGN>/g, '');
      }

      // Handle Headings and Lists
      if (processedLine.includes('<H1>')) {
        heading = HeadingLevel.HEADING_1;
        processedLine = processedLine.replace(/<H1>|<\/H1>/g, '');
      } else if (processedLine.includes('<H2>')) {
        heading = HeadingLevel.HEADING_2;
        processedLine = processedLine.replace(/<H2>|<\/H2>/g, '');
      } else if (processedLine.includes('<LI>')) {
        isListItem = true;
        processedLine = processedLine.replace(/<LI>|<\/LI>/g, '');
      }

      // Handle inline styles using a simpler approach
      const smarterTokens = processedLine.split(/(<B>|<\/B>|<I>|<\/I>)/g);
      const textRuns: TextRun[] = [];
      let isBold = false;
      let isItalic = false;
      
      smarterTokens.forEach(token => {
        if (token === '<B>') isBold = true;
        else if (token === '</B>') isBold = false;
        else if (token === '<I>') isItalic = true;
        else if (token === '</I>') isItalic = false;
        else if (token) {
          textRuns.push(new TextRun({
            text: token,
            bold: isBold,
            italics: isItalic,
            font: 'Inter',
          }));
        }
      });

      children.push(new Paragraph({
        children: textRuns,
        heading,
        alignment,
        bullet: isListItem ? { level: 0 } : undefined,
        spacing: { after: 150 },
      }));
    });

    const doc = new Document({
      sections: [{ properties: {}, children: children }],
    });

    const blob = await Packer.toBlob(doc);
    saveAs(blob, `${file?.name.replace('.pdf', '') || 'extracted'}.docx`);
  };

  const generateIdml = async (taggedText: string) => {
    const zip = new JSZip();
    const fileName = file?.name.replace('.pdf', '') || 'extracted';
    const fontName = 'Inter';

    // 1. mimetype (MUST be first and NO COMPRESSION)
    zip.file("mimetype", "application/vnd.adobe.indesign-idml-package", { compression: "STORE" });

    // 2. META-INF/container.xml
    zip.file("META-INF/container.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<container version="1.0" xmlns="urn:oasis:names:tc:opendocument:xmlns:container">
  <rootfiles>
    <rootfile full-path="designmap.xml" media-type="application/vnd.adobe.indesign-idml-designmap"/>
  </rootfiles>
</container>`);

    // 3. designmap.xml
    zip.file("designmap.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<?aid pgm="InDesign" ver="15.0" dom="15.0"?>
<Document xmlns:idPkg="http://ns.adobe.com/AdobeInDesign/idml/1.0/packaging" DOMVersion="15.0" Self="d">
  <idPkg:Resources src="Resources/Fonts.xml"/>
  <idPkg:Resources src="Resources/Styles.xml"/>
  <idPkg:Resources src="Resources/Graphic.xml"/>
  <idPkg:MasterSpread src="MasterSpreads/MasterSpread_u1.xml"/>
  <idPkg:Spread src="Spreads/Spread_u1.xml"/>
  <idPkg:Story src="Stories/Story_u1.xml"/>
</Document>`);

    // 4. Resources/Fonts.xml
    zip.file("Resources/Fonts.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<idPkg:Resources xmlns:idPkg="http://ns.adobe.com/AdobeInDesign/idml/1.0/packaging" DOMVersion="15.0">
  <FontFamily Self="f_${fontName}" Name="${fontName}">
    <Font Self="f_${fontName}_Regular" Name="${fontName}" PostScriptName="${fontName}-Regular" FontStyleName="Regular" />
  </FontFamily>
</idPkg:Resources>`);

    // 5. Resources/Styles.xml
    zip.file("Resources/Styles.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<idPkg:Resources xmlns:idPkg="http://ns.adobe.com/AdobeInDesign/idml/1.0/packaging" DOMVersion="15.0">
  <RootParagraphStyleGroup Self="rpcg">
    <ParagraphStyle Self="ParagraphStyle/$ID/[No paragraph style]" Name="$ID/[No paragraph style]" AppliedFont="${fontName}" />
    <ParagraphStyle Self="ParagraphStyle/NormalParagraphStyle" Name="Normal" AppliedFont="${fontName}" />
    <ParagraphStyle Self="ParagraphStyle/Heading1" Name="Heading 1" PointSize="24" AppliedFont="${fontName}" />
    <ParagraphStyle Self="ParagraphStyle/Heading2" Name="Heading 2" PointSize="18" AppliedFont="${fontName}" />
    <ParagraphStyle Self="ParagraphStyle/BulletStyle" Name="Bullets" BulletsAndNumberingListType="BulletList" AppliedFont="${fontName}" />
  </RootParagraphStyleGroup>
  <RootCharacterStyleGroup Self="rccg">
    <CharacterStyle Self="CharacterStyle/$ID/[No character style]" Name="$ID/[No character style]" AppliedFont="${fontName}" />
    <CharacterStyle Self="CharacterStyle/Bold" Name="Bold" FontStyle="Bold" AppliedFont="${fontName}" />
    <CharacterStyle Self="CharacterStyle/Italic" Name="Italic" FontStyle="Italic" AppliedFont="${fontName}" />
    <CharacterStyle Self="CharacterStyle/BoldItalic" Name="BoldItalic" FontStyle="Bold Italic" AppliedFont="${fontName}" />
  </RootCharacterStyleGroup>
</idPkg:Resources>`);

    // 6. Resources/Graphic.xml (Standard defaults)
    zip.file("Resources/Graphic.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<idPkg:Resources xmlns:idPkg="http://ns.adobe.com/AdobeInDesign/idml/1.0/packaging" DOMVersion="15.0">
  <Color Self="Color/Black" Name="Black" ColorModel="Process" ColorSpace="CMYK" ColorValue="0 0 0 100" />
</idPkg:Resources>`);

    // 7. MasterSpreads/MasterSpread_u1.xml
    zip.file("MasterSpreads/MasterSpread_u1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<idPkg:MasterSpread xmlns:idPkg="http://ns.adobe.com/AdobeInDesign/idml/1.0/packaging" DOMVersion="15.0">
  <MasterSpread Self="u1" Name="A-Master" />
</idPkg:MasterSpread>`);

    // 8. Spreads/Spread_u1.xml
    zip.file("Spreads/Spread_u1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<idPkg:Spread xmlns:idPkg="http://ns.adobe.com/AdobeInDesign/idml/1.0/packaging" DOMVersion="15.0">
  <Spread Self="u1">
    <TextFrame Self="tf1" ParentStory="u1" ItemTransform="1 0 0 1 36 36">
      <PathGeometry>
        <GeometryPathType PathOpen="false">
          <PathPointType Anchor="0 0" LeftDirection="0 0" RightDirection="0 0" />
          <PathPointType Anchor="0 720" LeftDirection="0 720" RightDirection="0 720" />
          <PathPointType Anchor="540 720" LeftDirection="540 720" RightDirection="540 720" />
          <PathPointType Anchor="540 0" LeftDirection="540 0" RightDirection="540 0" />
        </GeometryPathType>
      </PathGeometry>
    </TextFrame>
  </Spread>
</idPkg:Spread>`);

    // 9. Stories/Story_u1.xml
    const storyParagraphs = taggedText.split('\n').map(line => {
      let content = line.trim();
      if (!content) return '';

      let pStyle = "NormalParagraphStyle";
      if (content.includes('<H1>')) { pStyle = "Heading1"; content = content.replace(/<H1>|<\/H1>/g, ''); }
      else if (content.includes('<H2>')) { pStyle = "Heading2"; content = content.replace(/<H2>|<\/H2>/g, ''); }
      else if (content.includes('<LI>')) { pStyle = "BulletStyle"; content = content.replace(/<LI>|<\/LI>/g, ''); }

      // Handle alignment markers
      content = content.replace(/<ALIGN:CENTER>|<ALIGN:RIGHT>|<\/ALIGN>/g, '');

      const tokens = content.split(/(<B>|<\/B>|<I>|<\/I>)/g);
      let charStyleRanges = '';
      let isBold = false;
      let isItalic = false;

      tokens.forEach(token => {
        if (token === '<B>') isBold = true;
        else if (token === '</B>') isBold = false;
        else if (token === '<I>') isItalic = true;
        else if (token === '</I>') isItalic = false;
        else if (token) {
          const appliedStyle = (isBold && isItalic) ? "BoldItalic" : isBold ? "Bold" : isItalic ? "Italic" : "$ID/[No character style]";
          const escapedToken = token.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
          charStyleRanges += `<CharacterStyleRange AppliedCharacterStyle="CharacterStyle/${appliedStyle}" AppliedFont="Inter"><Content>${escapedToken}</Content></CharacterStyleRange>`;
        }
      });

      return `<ParagraphStyleRange AppliedParagraphStyle="ParagraphStyle/${pStyle}">${charStyleRanges}</ParagraphStyleRange>`;
    }).filter(p => p).join('\n<Br/>\n');

    zip.file("Stories/Story_u1.xml", `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<idPkg:Story xmlns:idPkg="http://ns.adobe.com/AdobeInDesign/idml/1.0/packaging" DOMVersion="15.0">
  <Story Self="u1">
    ${storyParagraphs}
  </Story>
</idPkg:Story>`);

    const blob = await zip.generateAsync({ type: "blob" });
    saveAs(blob, `${fileName}.idml`);
  };

  const reset = () => {
    setFile(null);
    setStatus('idle');
    setProgress(0);
    setExtractedText('');
    setErrorMessage(null);
  };

  return (
    <div className="min-h-screen bg-[#0c0d10] text-zinc-300 font-sans selection:bg-indigo-500/30">
      {/* Header */}
      <header className="border-b border-white/5 bg-[#0c0d10]/80 backdrop-blur-md sticky top-0 z-10">
        <div className="max-w-4xl mx-auto px-6 py-4 flex items-center justify-between">
          <div className="flex items-center gap-3">
            <div className="w-10 h-10 bg-indigo-500 rounded-lg flex items-center justify-center">
              <FileText className="text-white w-6 h-6" />
            </div>
            <h1 className="text-xl font-semibold tracking-tight text-white flex items-center gap-2">
              Marathi-English Extractor
              <span className="text-indigo-400 text-[10px] font-mono px-1.5 py-0.5 border border-indigo-400/30 rounded">PRO</span>
            </h1>
          </div>
          <div className="text-xs font-mono text-zinc-500 bg-white/5 px-2 py-1 rounded">
            v1.0.0 • AI-POWERED
          </div>
        </div>
      </header>

      <main className="max-w-4xl mx-auto px-6 py-12">
        <div className="flex flex-col items-center">
          
          {/* Main Card Container */}
          <div className="w-full max-w-2xl bg-zinc-900/30 rounded-3xl border border-white/10 shadow-2xl overflow-hidden min-h-[400px] flex flex-col items-center justify-center p-8 relative">
            
            <AnimatePresence mode="wait">
              {status === 'idle' && (
                <motion.div 
                  key="idle"
                  initial={{ opacity: 0, y: 10 }}
                  animate={{ opacity: 1, y: 0 }}
                  exit={{ opacity: 0, y: -10 }}
                  className="w-full flex flex-col items-center text-center"
                >
                  <div 
                    onClick={() => fileInputRef.current?.click()}
                    className="w-full aspect-video border-2 border-dashed border-white/10 rounded-2xl flex flex-col items-center justify-center gap-4 cursor-pointer hover:border-indigo-500/50 hover:bg-white/5 transition-all group"
                  >
                    <div className="w-16 h-16 bg-white/5 rounded-full flex items-center justify-center group-hover:scale-110 transition-transform">
                      <FileUp className="w-8 h-8 text-zinc-500 group-hover:text-indigo-400" />
                    </div>
                    <div>
                      <p className="text-lg font-medium text-white">Click to upload or drag and drop</p>
                      <p className="text-sm text-zinc-500">Supported format: PDF</p>
                    </div>
                  </div>
                  <input 
                    type="file" 
                    ref={fileInputRef}
                    onChange={handleFileChange}
                    className="hidden" 
                    accept=".pdf"
                  />
                  
                  {file && (
                    <motion.div 
                      initial={{ opacity: 0, height: 0 }}
                      animate={{ opacity: 1, height: 'auto' }}
                      className="mt-6 w-full"
                    >
                      <div className="bg-black/20 rounded-xl p-4 flex flex-col gap-4 border border-white/5">
                        <div className="flex items-center justify-between w-full">
                          <div className="flex items-center gap-3">
                            <FileText className="text-indigo-400" />
                            <div className="text-left">
                              <p className="font-medium max-w-[200px] truncate text-white">{file.name}</p>
                              <p className="text-xs text-zinc-500">{(file.size / 1024 / 1024).toFixed(2)} MB</p>
                            </div>
                          </div>
                        </div>

                        {/* Export Format Section */}
                        <div className="space-y-2">
                           <p className="text-[10px] uppercase tracking-widest text-zinc-500 font-bold ml-1">Export Format</p>
                           <div className="flex bg-black/40 rounded-2xl p-1 border border-white/5">
                            <button 
                              onClick={() => setExportFormat('docx')}
                              className={`flex-1 py-3 rounded-xl transition-all font-medium text-sm flex items-center justify-center gap-2 ${exportFormat === 'docx' ? 'bg-indigo-600 text-white shadow-lg' : 'text-zinc-500 hover:text-zinc-300'}`}
                            >
                              <FileText className="w-4 h-4" />
                              DOCX (Word)
                            </button>
                            <button 
                              onClick={() => setExportFormat('idml')}
                              className={`flex-1 py-3 rounded-xl transition-all font-medium text-sm flex items-center justify-center gap-2 ${exportFormat === 'idml' ? 'bg-indigo-600 text-white shadow-lg' : 'text-zinc-500 hover:text-zinc-300'}`}
                            >
                               <Download className="w-4 h-4" />
                              IDML (InDesign)
                            </button>
                          </div>
                        </div>

                        <button 
                          onClick={processFile}
                          className="bg-indigo-600 text-white w-full py-4 rounded-xl font-bold hover:bg-indigo-500 transition-colors shadow-[0_0_20px_rgba(79,70,229,0.3)] active:scale-95"
                        >
                          Extract Now
                        </button>
                      </div>
                    </motion.div>
                  )}
                </motion.div>
              )}

              {(status === 'uploading' || status === 'processing' || status === 'generating') && (
                <motion.div 
                  key="loading"
                  initial={{ opacity: 0, scale: 0.95 }}
                  animate={{ opacity: 1, scale: 1 }}
                  className="w-full h-full flex flex-col items-center justify-center gap-6 relative"
                >
                  {/* Scanning Line Animation */}
                  {status === 'processing' && (
                    <motion.div 
                      initial={{ top: '0%' }}
                      animate={{ top: '100%' }}
                      transition={{ duration: 2, repeat: Infinity, ease: "linear" }}
                      className="absolute left-0 right-0 h-px bg-indigo-500/50 shadow-[0_0_15px_rgba(99,102,241,0.5)] z-10"
                    />
                  )}

                  <div className="relative">
                    <div className="w-28 h-28 rounded-full border-4 border-white/5 border-t-indigo-500 animate-spin" />
                    <div className="absolute inset-0 flex flex-col items-center justify-center">
                      <span className="text-xl font-mono font-bold text-white tracking-widest leading-none">{Math.round(progress)}%</span>
                      <span className="text-[8px] uppercase tracking-tighter text-zinc-500 mt-1">Complete</span>
                    </div>
                  </div>
                  <div className="text-center">
                    <h3 className="text-xl font-semibold capitalize text-white">{status}...</h3>
                    <p className="text-zinc-500 mt-2 max-w-[280px] mx-auto text-sm">
                      {status === 'uploading' && 'Initializing secure handoff...'}
                      {status === 'processing' && 'Neural Engine analyzing Marathi & English dialects...'}
                      {status === 'generating' && 'Finalizing document formatting structure...'}
                    </p>
                  </div>
                  <div className="w-full max-w-xs h-1 bg-white/5 rounded-full overflow-hidden mt-2">
                    <motion.div 
                      className="h-full bg-indigo-500"
                      initial={{ width: 0 }}
                      animate={{ width: `${progress}%` }}
                      transition={{ duration: 0.5 }}
                    />
                  </div>
                </motion.div>
              )}

              {status === 'completed' && (
                <motion.div 
                  key="completed"
                  initial={{ opacity: 0, y: 10 }}
                  animate={{ opacity: 1, y: 0 }}
                  className="flex flex-col items-center text-center gap-6"
                >
                  <div className="w-20 h-20 bg-green-500/10 rounded-full flex items-center justify-center border border-green-500/20">
                    <CheckCircle2 className="w-10 h-10 text-green-500" />
                  </div>
                  <div>
                    <h3 className="text-2xl font-bold text-white">Successfully Extracted!</h3>
                    <p className="text-zinc-500 mt-2">Your document is ready for download.</p>
                  </div>
                  <div className="flex flex-col gap-3 w-full">
                    <div className="w-full bg-black/40 rounded-2xl p-4 border border-white/10 text-left max-h-[300px] overflow-y-auto mb-4 font-sans text-sm whitespace-pre-wrap">
                      <p className="text-[10px] uppercase tracking-widest text-zinc-500 font-bold mb-2">Preview (Extracted Content)</p>
                      {extractedText}
                    </div>
                    <button 
                      onClick={() => exportFormat === 'docx' ? generateDocx(extractedText) : generateIdml(extractedText)}
                      className="bg-indigo-600 text-white px-8 py-4 rounded-2xl font-bold flex items-center justify-center gap-2 hover:bg-indigo-500 transition-colors shadow-[0_0_30px_rgba(79,70,229,0.4)] w-full"
                    >
                      <Download className="w-5 h-5" />
                      Download {exportFormat.toUpperCase()} File
                    </button>
                    <button 
                      onClick={reset}
                      className="text-zinc-500 hover:text-white transition-colors text-sm"
                    >
                      Start New Extraction
                    </button>
                  </div>
                </motion.div>
              )}

              {status === 'error' && (
                <motion.div 
                  key="error"
                  initial={{ opacity: 0, y: 10 }}
                  animate={{ opacity: 1, y: 0 }}
                  className="flex flex-col items-center text-center gap-6"
                >
                  <div className="w-20 h-20 bg-red-500/10 rounded-full flex items-center justify-center border border-red-500/20">
                    <AlertCircle className="w-10 h-10 text-red-500" />
                  </div>
                  <div>
                    <h3 className="text-2xl font-bold text-white">Extraction Failed</h3>
                    <p className="text-red-400 mt-2">{errorMessage}</p>
                  </div>
                  <button 
                    onClick={reset}
                    className="bg-zinc-800 text-white px-8 py-3 rounded-2xl font-bold hover:bg-zinc-700 transition-colors"
                  >
                    Try Again
                  </button>
                </motion.div>
              )}
            </AnimatePresence>
          </div>

          {/* Features Section */}
          <div className="mt-16 grid grid-cols-1 md:grid-cols-3 gap-8 w-full">
            <div className="p-6 bg-zinc-900/20 rounded-2xl border border-white/5 shadow-sm">
              <div className="w-10 h-10 bg-indigo-500/10 rounded-lg flex items-center justify-center mb-4 text-indigo-400">
                <CheckCircle2 className="w-6 h-6" />
              </div>
              <h4 className="font-semibold mb-2 text-white">Dual OCR</h4>
              <p className="text-sm text-zinc-500">Native support for Marathi (Devanagari) and English script recognition.</p>
            </div>
            <div className="p-6 bg-zinc-900/20 rounded-2xl border border-white/5 shadow-sm">
              <div className="w-10 h-10 bg-indigo-500/10 rounded-lg flex items-center justify-center mb-4 text-indigo-400">
                <FileText className="w-6 h-6" />
              </div>
              <h4 className="font-semibold mb-2 text-white">Smart Layout</h4>
              <p className="text-sm text-zinc-500">Preserves document structure including headings, lists, and paragraphs.</p>
            </div>
            <div className="p-6 bg-zinc-900/20 rounded-2xl border border-white/5 shadow-sm">
              <div className="w-10 h-10 bg-indigo-500/10 rounded-lg flex items-center justify-center mb-4 text-indigo-400">
                <Download className="w-6 h-6" />
              </div>
              <h4 className="font-semibold mb-2 text-white">Pro Export</h4>
              <p className="text-sm text-zinc-500">Instant generation of production-ready Microsoft Word documents.</p>
            </div>
          </div>
        </div>
      </main>

      <footer className="mt-auto py-12 border-t border-white/5">
        <div className="max-w-4xl mx-auto px-6 flex flex-col md:flex-row items-center justify-between gap-4 text-zinc-600 text-xs">
          <div className="flex gap-6">
            <div className="flex items-center gap-2">
              <div className="w-2 h-2 bg-green-500 rounded-full"></div>
              <span className="uppercase tracking-widest">Engine: Neural-Extraction v3.4</span>
            </div>
            <div className="flex items-center gap-2">
              <div className="w-2 h-2 bg-zinc-600 rounded-full"></div>
              <span className="uppercase tracking-widest">Formatting: Preserved</span>
            </div>
          </div>
          <p>© 2026 Marathi-English AI Extractor • Secure Cloud Processing</p>
        </div>
      </footer>
    </div>
  );
}
