/** File > Options > Trust Center: PowerPoint's wording, with Word named in the info text. */
export declare const enTrust: {
    'Help keep your documents safe and secure.': string;
    'Security settings': string;
    'These settings help keep the content you open safe. We recommend the defaults.': string;
    'Download fonts that are not installed or embedded (Google Fonts)': string;
    'When on, your browser contacts fonts.googleapis.com and fonts.gstatic.com (or the font server your organisation set up) to get missing fonts. When off, text uses installed, embedded or substitute fonts, so line breaks can differ from Word.': string;
    'This setting is managed by your organization': string;
};
type Trust = Record<keyof typeof enTrust, string>;
export declare const frTrust: Trust;
export declare const deTrust: Trust;
export declare const esTrust: Trust;
export declare const zhTrust: Trust;
export {};
