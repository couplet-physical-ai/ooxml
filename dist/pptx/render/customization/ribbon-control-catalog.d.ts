/**
 * The stable id of every ribbon GROUP and every CONTROL inside a group, for
 * `ribbon.hiddenGroups` and `ribbon.hiddenButtons`.
 *
 * Ids are `<tab>.<group>` for a group and `<tab>.<group>.<control>` for a
 * control, for example `home.font` and `home.font.bold`. The tab part is a
 * `ToolbarTabId` or a contextual tab id (`shapeFormat`, `pictureFormat`,
 * `tableDesign`, `chartDesign`, `smartArtDesign`). The names follow
 * PowerPoint's own group captions, so a host that knows PowerPoint can guess
 * them.
 *
 * Every binding tags the matching markup with `data-ribbon-group` /
 * `data-ribbon-control` (see `ribbon-control-visibility.ts`), and the shared
 * stylesheet built from a resolved customisation hides what the host named.
 * The union types below are derived from this one object, so an id used in
 * a binding or a host that is not listed here is a compile error.
 *
 * The labels are English documentation strings for the generated reference
 * (`docs/guide/customization.md`), not UI copy.
 *
 * @module render/customization/ribbon-control-catalog
 */
export type { ControlLabels, GroupEntry, TabEntry } from './ribbon-control-catalog-types.js';
export declare const RIBBON_CONTROL_CATALOG: {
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
    readonly transitions: {
        readonly preview: {
            readonly label: 'Preview';
            readonly controls: {
                readonly preview: 'Preview';
            };
        };
        readonly transitionToThisSlide: {
            readonly label: 'Transition to This Slide';
            readonly controls: {
                readonly gallery: 'Transition gallery';
                readonly effectOptions: 'Effect Options';
            };
        };
        readonly timing: {
            readonly label: 'Timing';
            readonly controls: {
                readonly sound: 'Sound';
                readonly duration: 'Duration';
                readonly applyToAll: 'Apply To All';
                readonly advanceOnClick: 'On Mouse Click';
                readonly advanceAfter: 'After';
            };
        };
    };
    readonly animations: {
        readonly preview: {
            readonly label: 'Preview';
            readonly controls: {
                readonly preview: 'Preview';
            };
        };
        readonly animation: {
            readonly label: 'Animation';
            readonly controls: {
                readonly gallery: 'Animation gallery';
                readonly effectOptions: 'Effect Options';
            };
        };
        readonly motionPath: {
            readonly label: 'Motion Paths';
            readonly controls: {
                readonly gallery: 'Motion path gallery';
            };
        };
        readonly advancedAnimation: {
            readonly label: 'Advanced Animation';
            readonly controls: {
                readonly addAnimation: 'Add Animation';
                readonly animationPane: 'Animation Pane';
                readonly trigger: 'Trigger';
                readonly animationPainter: 'Animation Painter';
                readonly remove: 'Remove animation';
            };
        };
        readonly timing: {
            readonly label: 'Timing';
            readonly controls: {
                readonly start: 'Start';
                readonly duration: 'Duration';
                readonly delay: 'Delay';
                readonly reorder: 'Reorder';
            };
        };
    };
    readonly slideShow: {
        readonly startSlideShow: {
            readonly label: 'Start Slide Show';
            readonly controls: {
                readonly fromBeginning: 'From Beginning';
                readonly fromCurrent: 'From Current Slide';
                readonly customShow: 'Custom Slide Show';
            };
        };
        readonly present: {
            readonly label: 'Present';
            readonly controls: {
                readonly presenterView: 'Presenter View';
                readonly broadcast: 'Present Online';
            };
        };
        readonly setUp: {
            readonly label: 'Set Up';
            readonly controls: {
                readonly setUpSlideShow: 'Set Up Slide Show';
                readonly hideSlide: 'Hide Slide';
                readonly rehearseTimings: 'Rehearse Timings';
                readonly record: 'Record';
                readonly rehearseWithCoach: 'Rehearse with Coach';
            };
        };
        readonly captions: {
            readonly label: 'Captions & Subtitles';
            readonly controls: {
                readonly subtitles: 'Always Use Subtitles';
                readonly subtitleSettings: 'Subtitle Settings';
            };
        };
    };
    readonly record: {
        readonly camera: {
            readonly label: 'Camera';
            readonly controls: {
                readonly cameo: 'Cameo';
            };
        };
        readonly record: {
            readonly label: 'Record';
            readonly controls: {
                readonly fromBeginning: 'From Beginning';
                readonly fromCurrent: 'From Current Slide';
            };
        };
        readonly manage: {
            readonly label: 'Manage';
            readonly controls: {
                readonly clear: 'Clear';
                readonly reset: 'Reset to Cameo';
            };
        };
        readonly help: {
            readonly label: 'Help';
            readonly controls: {
                readonly learnMore: 'Learn more';
            };
        };
    };
    readonly review: {
        readonly proofing: {
            readonly label: 'Proofing';
            readonly controls: {
                readonly spelling: 'Spelling';
                readonly thesaurus: 'Thesaurus';
            };
        };
        readonly accessibility: {
            readonly label: 'Accessibility';
            readonly controls: {
                readonly check: 'Check Accessibility';
            };
        };
        readonly language: {
            readonly label: 'Language';
            readonly controls: {
                readonly translate: 'Translate';
                readonly language: 'Language';
            };
        };
        readonly comments: {
            readonly label: 'Comments';
            readonly controls: {
                readonly newComment: 'New Comment';
                readonly delete: 'Delete';
                readonly deleteSlide: 'Delete Slide Comments';
                readonly deleteAll: 'Delete All Comments';
                readonly previous: 'Previous';
                readonly next: 'Next';
                readonly showComments: 'Show Comments';
            };
        };
        readonly compare: {
            readonly label: 'Compare';
            readonly controls: {
                readonly compare: 'Compare';
                readonly markAllRead: 'Mark all read';
            };
        };
        readonly protect: {
            readonly label: 'Protect';
            readonly controls: {
                readonly readOnly: 'Read-only';
                readonly restrictPermission: 'Restrict Permission';
            };
        };
        readonly ink: {
            readonly label: 'Ink';
            readonly controls: {
                readonly hideInk: 'Hide Ink';
            };
        };
    };
    readonly view: {
        readonly presentationViews: {
            readonly label: 'Presentation Views';
            readonly controls: {
                readonly normal: 'Normal';
                readonly outline: 'Outline View';
                readonly slideSorter: 'Slide Sorter';
                readonly notesPage: 'Notes Page';
                readonly readingView: 'Reading View';
            };
        };
        readonly masterViews: {
            readonly label: 'Master Views';
            readonly controls: {
                readonly slideMaster: 'Slide Master';
                readonly handoutMaster: 'Handout Master';
                readonly notesMaster: 'Notes Master';
            };
        };
        readonly show: {
            readonly label: 'Show';
            readonly controls: {
                readonly ruler: 'Ruler';
                readonly gridlines: 'Gridlines';
                readonly guides: 'Guides';
                readonly snapToGrid: 'Snap to Grid';
                readonly snapToShape: 'Snap to Shape';
                readonly addGuide: 'Add horizontal / vertical guide';
                readonly selectionPane: 'Selection Pane';
                readonly eyedropper: 'Eyedropper';
                readonly notes: 'Notes';
            };
        };
        readonly colorGrayscale: {
            readonly label: 'Color/Grayscale';
            readonly controls: {
                readonly color: 'Color';
                readonly grayscale: 'Grayscale';
                readonly blackAndWhite: 'Black and White';
            };
        };
        readonly zoom: {
            readonly label: 'Zoom';
            readonly controls: {
                readonly zoom: 'Zoom';
                readonly fitToWindow: 'Fit to Window';
            };
        };
        readonly window: {
            readonly label: 'Window';
            readonly controls: {
                readonly templateEditing: 'Edit template elements';
                readonly macros: 'Macros';
            };
        };
    };
    readonly help: {
        readonly help: {
            readonly label: 'Help';
            readonly controls: {
                readonly options: 'Options';
                readonly keyboardShortcuts: 'Keyboard shortcuts';
                readonly accessibility: 'Accessibility checker';
            };
        };
    };
    readonly shapeFormat: {
        readonly shapeStyles: {
            readonly label: 'Shape Styles';
            readonly controls: {
                readonly gallery: 'Shape Styles gallery';
                readonly shapeEffects: 'Shape Effects gallery';
            };
        };
        readonly wordArtStyles: {
            readonly label: 'WordArt Styles';
            readonly controls: {
                readonly gallery: 'WordArt Styles gallery';
            };
        };
        readonly arrange: {
            readonly label: 'Arrange';
            readonly controls: {
                readonly rotateRight: 'Rotate Right 90°';
                readonly rotateLeft: 'Rotate Left 90°';
                readonly selectionPane: 'Selection Pane';
            };
        };
        readonly size: {
            readonly label: 'Size';
            readonly controls: {
                readonly height: 'Height';
                readonly width: 'Width';
            };
        };
        readonly accessibility: {
            readonly label: 'Alt Text';
            readonly controls: {
                readonly altText: 'Alt Text';
            };
        };
    };
    readonly pictureFormat: {
        readonly adjust: {
            readonly label: 'Adjust';
            readonly controls: {
                readonly corrections: 'Corrections gallery';
                readonly color: 'Color gallery';
                readonly artisticEffects: 'Artistic Effects gallery';
                readonly removeBackground: 'Remove Background';
                readonly compress: 'Compress Pictures';
                readonly changePicture: 'Change Picture';
                readonly resetPicture: 'Reset Picture';
                readonly resetSize: 'Reset Picture & Size';
            };
        };
        readonly pictureStyles: {
            readonly label: 'Picture Styles';
            readonly controls: {
                readonly gallery: 'Picture Styles gallery';
                readonly pictureEffects: 'Picture Effects gallery';
                readonly graphicsFill: 'Graphics Fill gallery';
                readonly border: 'Picture Border';
                readonly layout: 'Picture Layout';
            };
        };
        readonly size: {
            readonly label: 'Size';
            readonly controls: {
                readonly crop: 'Crop';
                readonly cropToShape: 'Crop to Shape';
            };
        };
        readonly accessibility: {
            readonly label: 'Alt Text';
            readonly controls: {
                readonly altText: 'Alt Text';
            };
        };
        readonly arrange: {
            readonly label: 'Arrange';
            readonly controls: {
                readonly rotateRight: 'Rotate Right 90°';
                readonly rotateLeft: 'Rotate Left 90°';
                readonly selectionPane: 'Selection Pane';
            };
        };
    };
    readonly tableDesign: {
        readonly tableStyles: {
            readonly label: 'Table Styles';
            readonly controls: {
                readonly gallery: 'Table Styles gallery';
                readonly shading: 'Shading';
                readonly borders: 'Borders';
            };
        };
        readonly drawBorders: {
            readonly label: 'Draw Borders';
            readonly controls: {
                readonly penStyle: 'Pen Style';
                readonly penWeight: 'Pen Weight';
                readonly penColor: 'Pen Color';
            };
        };
    };
    readonly tableLayout: {
        readonly table: {
            readonly label: 'Table';
            readonly controls: {
                readonly select: 'Select';
                readonly viewGridlines: 'View Gridlines';
            };
        };
        readonly rowsColumns: {
            readonly label: 'Rows & Columns';
            readonly controls: {
                readonly deleteRows: 'Delete Rows';
                readonly deleteColumns: 'Delete Columns';
                readonly insertAbove: 'Insert Above';
                readonly insertBelow: 'Insert Below';
                readonly insertLeft: 'Insert Left';
                readonly insertRight: 'Insert Right';
            };
        };
        readonly merge: {
            readonly label: 'Merge';
            readonly controls: {
                readonly mergeCells: 'Merge Cells';
                readonly splitCells: 'Split Cells';
            };
        };
        readonly cellSize: {
            readonly label: 'Cell Size';
            readonly controls: {
                readonly distributeRows: 'Distribute Rows';
                readonly distributeColumns: 'Distribute Columns';
            };
        };
        readonly alignment: {
            readonly label: 'Alignment';
            readonly controls: {
                readonly alignLeft: 'Align Left';
                readonly alignCenter: 'Center';
                readonly alignRight: 'Align Right';
                readonly alignTop: 'Align Top';
                readonly alignMiddle: 'Center Vertically';
                readonly alignBottom: 'Align Bottom';
                readonly textDirection: 'Text Direction';
                readonly cellMargins: 'Cell Margins';
            };
        };
        readonly tableSize: {
            readonly label: 'Table Size';
            readonly controls: {
                readonly size: 'Table Size';
            };
        };
        readonly arrange: {
            readonly label: 'Arrange';
            readonly controls: {
                readonly arrange: 'Arrange';
            };
        };
    };
    readonly chartDesign: {
        readonly chartLayouts: {
            readonly label: 'Chart Layouts';
            readonly controls: {
                readonly addChartElement: 'Add Chart Element';
                readonly quickLayout: 'Quick Layout gallery';
            };
        };
        readonly chartStyles: {
            readonly label: 'Chart Styles';
            readonly controls: {
                readonly changeColors: 'Change Colors gallery';
                readonly gallery: 'Chart Styles gallery';
            };
        };
        readonly data: {
            readonly label: 'Data';
            readonly controls: {
                readonly selectData: 'Select Data';
                readonly editData: 'Edit Data';
            };
        };
        readonly type: {
            readonly label: 'Type';
            readonly controls: {
                readonly changeChartType: 'Change Chart Type';
            };
        };
    };
    readonly chartFormat: {
        readonly currentSelection: {
            readonly label: 'Current Selection';
            readonly controls: {
                readonly chartElements: 'Chart Elements';
                readonly formatSelection: 'Format Selection';
                readonly resetToMatchStyle: 'Reset to Match Style';
            };
        };
    };
    readonly smartArtDesign: {
        readonly createGraphic: {
            readonly label: 'Create Graphic';
            readonly controls: {
                readonly addShape: 'Add Shape';
                readonly addShapeBefore: 'Add Shape Before';
                readonly addShapeAbove: 'Add Shape Above';
                readonly addBullet: 'Add Bullet';
                readonly textPane: 'Text Pane';
                readonly promote: 'Promote';
                readonly demote: 'Demote';
                readonly rightToLeft: 'Right to Left';
                readonly moveUp: 'Move Up';
                readonly moveDown: 'Move Down';
            };
        };
        readonly layouts: {
            readonly label: 'Layouts';
            readonly controls: {
                readonly gallery: 'Layouts gallery';
            };
        };
        readonly smartArtStyles: {
            readonly label: 'SmartArt Styles';
            readonly controls: {
                readonly changeColors: 'Change Colors gallery';
                readonly gallery: 'SmartArt Styles gallery';
            };
        };
        readonly reset: {
            readonly label: 'Reset';
            readonly controls: {
                readonly resetGraphic: 'Reset Graphic';
                readonly convert: 'Convert';
            };
        };
    };
    readonly videoFormat: {
        readonly poster: {
            readonly label: 'Poster Frame';
            readonly controls: {
                readonly current: 'Current Frame';
                readonly file: 'Image from File';
                readonly reset: 'Reset Poster Frame';
            };
        };
        readonly adjust: {
            readonly label: 'Adjust';
            readonly controls: {
                readonly corrections: 'Corrections';
                readonly color: 'Color';
            };
        };
        readonly pictureStyles: {
            readonly label: 'Video Styles';
            readonly controls: {
                readonly gallery: 'Video Styles';
                readonly shape: 'Video Shape';
                readonly border: 'Video Border';
                readonly effects: 'Video Effects';
            };
        };
        readonly arrange: {
            readonly label: 'Arrange';
            readonly controls: {
                readonly rotateRight: 'Rotate Right 90°';
            };
        };
        readonly size: {
            readonly label: 'Size';
            readonly controls: {
                readonly width: 'Width';
                readonly height: 'Height';
                readonly crop: 'Crop';
            };
        };
    };
    readonly audioFormat: {
        readonly adjust: {
            readonly label: 'Adjust';
            readonly controls: {
                readonly corrections: 'Corrections';
                readonly color: 'Color';
            };
        };
        readonly pictureStyles: {
            readonly label: 'Picture Styles';
            readonly controls: {
                readonly gallery: 'Picture Styles';
                readonly shape: 'Shape';
                readonly border: 'Border';
                readonly effects: 'Picture Effects';
            };
        };
        readonly arrange: {
            readonly label: 'Arrange';
            readonly controls: {
                readonly rotateRight: 'Rotate Right 90°';
            };
        };
        readonly size: {
            readonly label: 'Size';
            readonly controls: {
                readonly width: 'Width';
                readonly height: 'Height';
            };
        };
    };
    readonly playback: {
        readonly bookmarks: {
            readonly label: 'Bookmarks';
            readonly controls: {
                readonly add: 'Add Bookmark';
                readonly remove: 'Remove Bookmark';
            };
        };
        readonly editing: {
            readonly label: 'Editing';
            readonly controls: {
                readonly trim: 'Trim';
                readonly fadeIn: 'Fade In';
                readonly fadeOut: 'Fade Out';
            };
        };
        readonly options: {
            readonly label: 'Playback';
            readonly controls: {
                readonly volume: 'Volume';
                readonly start: 'Start';
                readonly fullScreen: 'Play Full Screen';
                readonly hide: 'Hide While Not Playing';
                readonly loop: 'Loop until Stopped';
                readonly rewind: 'Rewind after Playing';
                readonly across: 'Play Across Slides';
            };
        };
    };
    readonly smartArtFormat: {
        readonly shapes: {
            readonly label: 'Shapes';
            readonly controls: {
                readonly shape: 'Change Shape';
                readonly larger: 'Larger';
                readonly smaller: 'Smaller';
            };
        };
        readonly shapeStyles: {
            readonly label: 'Shape Styles';
            readonly controls: {
                readonly gallery: 'Shape Styles';
                readonly fill: 'Shape Fill';
                readonly border: 'Shape Outline';
            };
        };
        readonly wordArtStyles: {
            readonly label: 'WordArt Styles';
            readonly controls: {
                readonly gallery: 'WordArt Styles';
                readonly color: 'Text Fill';
                readonly bold: 'Bold';
                readonly italic: 'Italic';
            };
        };
        readonly arrange: {
            readonly label: 'Arrange';
            readonly controls: {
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
        };
        readonly size: {
            readonly label: 'Size';
            readonly controls: {
                readonly width: 'Width';
                readonly height: 'Height';
            };
        };
    };
};
//# sourceMappingURL=ribbon-control-catalog.d.ts.map