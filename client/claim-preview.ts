import { Injectable } from "@angular/core";

@Injectable({ providedIn: "root" })
export class ClaimPreview {
  renderNotes(notes: string): string {
    return this.encodeText(notes);
  }

  renderProvider(provider: string): string {
    return "<p>" + this.encodeText(provider) + "</p>";
  }

  private encodeText(value: string): string {
    return (value ?? "")
      .replace(/&/g, "&amp;")
      .replace(/</g, "&lt;")
      .replace(/>/g, "&gt;")
      .replace(/"/g, "&quot;")
      .replace(/'/g, "&#39;");
  }
}
