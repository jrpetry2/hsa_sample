import { Injectable } from "@angular/core";
import { DomSanitizer, SafeHtml } from "@angular/platform-browser";

@Injectable({ providedIn: "root" })
export class ClaimPreview {
  constructor(private sanitizer: DomSanitizer) {}

  renderNotes(notes: string): SafeHtml {
    return this.sanitizer.bypassSecurityTrustHtml(notes);
  }

  renderProvider(provider: string): SafeHtml {
    return this.sanitizer.bypassSecurityTrustHtml("<p>" + provider + "</p>");
  }
}
