/**
 * Framework-agnostic formatting helpers that turn a tool name + raw JSON args
 * into a short, human-readable summary for the tool-call cards (e.g.
 * `update_text` -> "Update text"; `{ slideIndex: 2 }` -> "slide 3"). Shared by
 * every binding's chat panel so tool cards read identically across bindings.
 */
/** Turn a snake_case tool name into a Title Case label. */
export declare function toolLabel(toolName: string): string;
/** A compact `key: value` args summary, at most a few fields. */
export declare function summarizeToolArgs(input: unknown): string;
/**
 * A coarse icon category for a tool activity, so every binding can pick a
 * matching icon from its own icon set (React uses lucide, etc.) without the
 * shared layer depending on any icon library.
 */
export type ToolActivityIcon = 'view' | 'text' | 'shape' | 'theme' | 'table' | 'slide' | 'chart' | 'move' | 'delete' | 'search' | 'nav' | 'animation' | 'notes' | 'tool';
/** Which tense the activity phrase should read in. */
export type ToolActivityTense = 'present' | 'past';
/** A friendly, non-technical description of one tool invocation. */
export interface ToolActivity {
    /** Icon category the binding maps to a concrete glyph. */
    icon: ToolActivityIcon;
    /** Plain-language phrase, e.g. "Looked at slide 5" / "Merged two tables". */
    label: string;
}
/**
 * Turn a tool name + its input into a friendly, non-technical activity line for
 * the chat transcript, e.g. `get_slide` + `{ slideIndex: 4 }` -> "Looked at
 * slide 5"; `merge_tables` -> "Merged two tables". Never leaks element ids or
 * raw argument JSON; only a slide number or a safe text snippet is included.
 * Unknown tools fall back to a title-cased label.
 */
export declare function describeToolActivity(toolName: string, input: unknown, tense?: ToolActivityTense): ToolActivity;
//# sourceMappingURL=tool-summary.d.ts.map