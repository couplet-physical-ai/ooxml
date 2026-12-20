// src/files/content-replacement.ts
var refusal = (message) => Object.assign(new Error(message), { name: "AbortError" }), isReplacementRefusal = (cause) => cause instanceof Error && cause.name === "AbortError";
function assertReplaceable(state) {
  if (!state.open)
    throw refusal("The document is no longer open, so its content was not replaced.");
  if (state.readOnly)
    throw refusal("The document is read-only, so its content cannot be replaced.");
  if (state.shared)
    throw refusal(
      "The document is shared in a room, which owns its content. Leave the room first."
    );
  if (state.changed)
    throw refusal("The document changed while its new content was read, so it was not replaced.");
}

export { assertReplaceable, isReplacementRefusal };
