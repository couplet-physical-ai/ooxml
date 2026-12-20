export declare const CONTEXTUAL_ARRANGE_CONTROLS: {
    readonly bringForward: 'Bring Forward';
    readonly sendBackward: 'Send Backward';
    readonly bringToFront: 'Bring to Front';
    readonly sendToBack: 'Send to Back';
    readonly flipHorizontal: 'Flip Horizontal';
    readonly flipVertical: 'Flip Vertical';
    readonly group: 'Group';
    readonly ungroup: 'Ungroup';
    readonly align: 'Align';
    readonly mergeShapes: 'Merge Shapes';
    readonly crop: 'Crop';
    readonly outlineWidth: 'Outline width';
};
export declare const RIBBON_CATALOG_CORE_TABS: {
    readonly home: {
        readonly clipboard: {
            readonly label: 'Clipboard';
            readonly controls: {
                readonly paste: 'Paste';
                readonly cut: 'Cut';
                readonly copy: 'Copy';
                readonly formatPainter: 'Format Painter';
            };
        };
        readonly slides: {
            readonly label: 'Slides';
            readonly controls: {
                readonly newSlide: 'New Slide';
                readonly layout: 'Layout';
                readonly reset: 'Reset';
                readonly section: 'Section';
                readonly slideTemplates: 'Slide templates (New Slide menu entry)';
            };
        };
        readonly font: {
            readonly label: 'Font';
            readonly controls: {
                readonly fontFamily: 'Font';
                readonly fontSize: 'Font Size';
                readonly increaseFontSize: 'Increase Font Size';
                readonly decreaseFontSize: 'Decrease Font Size';
                readonly clearFormatting: 'Clear All Formatting';
                readonly bold: 'Bold';
                readonly italic: 'Italic';
                readonly underline: 'Underline';
                readonly strikethrough: 'Strikethrough';
                readonly shadow: 'Text Shadow';
                readonly characterSpacing: 'Character Spacing';
                readonly changeCase: 'Change Case';
                readonly fontColor: 'Font Color';
                readonly highlightColor: 'Text Highlight Color';
                readonly superscript: 'Superscript';
                readonly subscript: 'Subscript';
            };
        };
        readonly paragraph: {
            readonly label: 'Paragraph';
            readonly controls: {
                readonly bullets: 'Bullets (toggle and gallery)';
                readonly numbering: 'Numbering (toggle and gallery)';
                readonly decreaseIndent: 'Decrease List Level';
                readonly increaseIndent: 'Increase List Level';
                readonly lineSpacing: 'Line Spacing';
                readonly alignLeft: 'Align Left';
                readonly alignCenter: 'Center';
                readonly alignRight: 'Align Right';
                readonly justify: 'Justify';
                readonly columns: 'Columns';
                readonly textDirection: 'Text Direction';
                readonly alignText: 'Align Text';
            };
        };
        readonly drawing: {
            readonly label: 'Drawing';
            readonly controls: {
                readonly shapes: 'Shapes';
                readonly arrange: 'Arrange';
                readonly positionSize: 'Position & Size';
                readonly selectionPane: 'Selection Pane';
                readonly quickStyles: 'Quick Styles gallery';
                readonly shapeFill: 'Shape Fill';
                readonly shapeOutline: 'Shape Outline';
                readonly shapeEffects: 'Shape Effects gallery';
                readonly rotateRight: 'Rotate Right 90°';
                readonly rotateLeft: 'Rotate Left 90°';
            };
        };
        readonly arrange: {
            readonly label: 'Arrange (legacy group alias)';
            readonly controls: {
                readonly bringForward: 'Bring Forward';
                readonly sendBackward: 'Send Backward';
                readonly bringToFront: 'Bring to Front';
                readonly sendToBack: 'Send to Back';
                readonly flipHorizontal: 'Flip Horizontal';
                readonly flipVertical: 'Flip Vertical';
                readonly group: 'Group';
                readonly ungroup: 'Ungroup';
                readonly mergeShapes: 'Merge Shapes';
                readonly crop: 'Crop';
                readonly outlineWidth: 'Outline width';
                readonly duplicate: 'Duplicate';
                readonly delete: 'Delete';
                readonly align: 'Align and Distribute (alias)';
                readonly 'align-left': 'Align Left';
                readonly 'align-center': 'Align Center';
                readonly 'align-right': 'Align Right';
                readonly 'align-top': 'Align Top';
                readonly 'align-middle': 'Align Middle';
                readonly 'align-bottom': 'Align Bottom';
                readonly 'distribute-horizontal': 'Distribute Horizontally';
                readonly 'distribute-vertical': 'Distribute Vertically';
            };
        };
        readonly editing: {
            readonly label: 'Editing';
            readonly controls: {
                readonly find: 'Find';
                readonly replace: 'Replace';
                readonly select: 'Select';
            };
        };
        readonly addIns: {
            readonly label: 'Add-ins';
            readonly controls: {
                readonly addIns: 'Add-ins';
            };
        };
    };
    readonly insert: {
        readonly slides: {
            readonly label: 'Slides';
            readonly controls: {
                readonly newSlide: 'New Slide';
                readonly reuseSlides: 'Reuse Slides';
            };
        };
        readonly tables: {
            readonly label: 'Tables';
            readonly controls: {
                readonly table: 'Table';
            };
        };
        readonly images: {
            readonly label: 'Images';
            readonly controls: {
                readonly pictures: 'Pictures';
                readonly screenshot: 'Screenshot';
                readonly photoAlbum: 'Photo Album';
            };
        };
        readonly camera: {
            readonly label: 'Camera';
            readonly controls: {
                readonly cameo: 'Cameo';
            };
        };
        readonly illustrations: {
            readonly label: 'Illustrations';
            readonly controls: {
                readonly shapes: 'Shapes';
                readonly icons: 'Icons';
                readonly threeDModels: '3D Models';
                readonly smartArt: 'SmartArt';
                readonly chart: 'Chart';
            };
        };
        readonly forms: {
            readonly label: 'Forms';
            readonly controls: {
                readonly forms: 'Forms';
            };
        };
        readonly addIns: {
            readonly label: 'Add-ins';
            readonly controls: {
                readonly getAddIns: 'Get Add-ins';
                readonly myAddIns: 'My Add-ins';
            };
        };
        readonly links: {
            readonly label: 'Links';
            readonly controls: {
                readonly zoom: 'Zoom';
                readonly link: 'Link';
                readonly action: 'Action button';
            };
        };
        readonly comments: {
            readonly label: 'Comments';
            readonly controls: {
                readonly comment: 'Comment';
            };
        };
        readonly text: {
            readonly label: 'Text';
            readonly controls: {
                readonly textBox: 'Text Box';
                readonly headerFooter: 'Header & Footer';
                readonly wordArt: 'WordArt';
                readonly dateTime: 'Date & Time';
                readonly slideNumber: 'Slide Number';
                readonly object: 'Object';
                readonly field: 'Date & Time and Slide Number (deprecated alias: use dateTime and slideNumber)';
            };
        };
        readonly symbols: {
            readonly label: 'Symbols';
            readonly controls: {
                readonly equation: 'Equation';
                readonly symbol: 'Symbol';
            };
        };
        readonly media: {
            readonly label: 'Media';
            readonly controls: {
                readonly media: 'Video';
                readonly audio: 'Audio';
                readonly screenRecording: 'Screen Recording';
            };
        };
    };
    readonly draw: {
        readonly tools: {
            readonly label: 'Drawing Tools';
            readonly controls: {
                readonly select: 'Select';
                readonly pen: 'Pen';
                readonly highlighter: 'Highlighter';
                readonly freeform: 'Freeform';
                readonly eraser: 'Eraser';
                readonly penColor: 'Pen colour';
                readonly penWidth: 'Pen width';
            };
        };
        readonly selection: {
            readonly label: 'Select';
            readonly controls: {
                readonly lasso: 'Lasso Select';
            };
        };
        readonly pens: {
            readonly label: 'Pen presets';
            readonly controls: {
                readonly type: 'Pen type';
                readonly add: 'Add Pen';
                readonly presets: 'Pen presets';
                readonly remove: 'Remove preset';
            };
        };
        readonly convert: {
            readonly label: 'Convert';
            readonly controls: {
                readonly inkToShape: 'Ink to Shape';
                readonly inkToMath: 'Ink to Math';
            };
        };
        readonly guides: {
            readonly label: 'Guides';
            readonly controls: {
                readonly ruler: 'Ruler';
                readonly angle: 'Ruler angle';
            };
        };
        readonly replay: {
            readonly label: 'Ink Replay';
            readonly controls: {
                readonly start: 'Ink Replay';
                readonly play: 'Play or pause';
                readonly seek: 'Replay position';
                readonly close: 'Close replay';
            };
        };
    };
    readonly design: {
        readonly themes: {
            readonly label: 'Themes';
            readonly controls: {
                readonly gallery: 'Themes (inline gallery)';
                readonly browseThemes: 'Themes gallery';
                readonly editTheme: 'Edit theme';
            };
        };
        readonly variants: {
            readonly label: 'Variants';
            readonly controls: {
                readonly gallery: 'Variants (inline gallery)';
                readonly colors: 'Variants: Colors gallery';
                readonly fonts: 'Variants: Fonts gallery';
                readonly effects: 'Variants: Effects gallery';
                readonly backgroundStyles: 'Variants: Background Styles gallery';
            };
        };
        readonly customize: {
            readonly label: 'Customize';
            readonly controls: {
                readonly slideSize: 'Slide Size';
                readonly formatBackground: 'Format Background';
            };
        };
        readonly designer: {
            readonly label: 'Designer';
            readonly controls: {
                readonly designIdeas: 'Design Ideas';
            };
        };
    };
};
//# sourceMappingURL=ribbon-control-catalog-core.d.ts.map