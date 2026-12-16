import { Injectable } from "@angular/core";
import { SafeHtml } from "@angular/platform-browser";

@Injectable({ providedIn: "root" })
export class ClaimPreview {
  renderNotes(notes: string): SafeHtml {
    return this.encodeText(notes) as SafeHtml;
  }

  renderProvider(provider: string): SafeHtml {
    return ("<p>" + this.encodeText(provider) + "</p>") as SafeHtml;
  }

  private encodeText(value: string): string {
    const text = value == null ? "" : String(value);
    return text
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }
}
