import { sanitizeColor, sanitizeUserName } from 'ooxml-core/collab/light';

// src/docx/presence-profile.ts
function yjsPresenceProfile(raw) {
  let value = raw && typeof raw == "object" ? raw : {};
  return { name: sanitizeUserName(value.name, "Collaborator"), color: sanitizeColor(value.color) };
}

export { yjsPresenceProfile };
