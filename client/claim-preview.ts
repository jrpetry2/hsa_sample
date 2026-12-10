import { Injectable } from "@angular/core";
import DOMPurify from "dompurify";

const TEXT_ONLY = {
  ALLOWED_TAGS: [] as string[],
  ALLOWED_ATTR: [] as string[],
  KEEP_CONTENT: true,
};

function asText(value: string): string {
  const clean = DOMPurify.sanitize(value ?? "", TEXT_ONLY);
  return String(clean).replace(/[<>]/g, "");
}

@Injectable({ providedIn: "root" })
export class ClaimPreview {
  renderNotes(notes: string): string {
    return asText(notes);
  }

  renderProvider(provider: string): string {
    const text = asText(provider);
    return String(
      DOMPurify.sanitize("<p>" + text + "</p>", {
        ALLOWED_TAGS: ["p"],
        ALLOWED_ATTR: [],
      })
    );
  }
}
