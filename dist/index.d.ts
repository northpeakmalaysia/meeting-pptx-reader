/**
 * Built-in plugin — pptx-reader.
 *
 * Extracts per-slide text and speaker notes from .pptx artefacts. PPTX
 * is a zip of XML — we use `unzipper` to walk slides and a tiny XML
 * regex pass to pull <a:t> text runs and notesSlide content.
 *
 * Dependency: `unzipper`.
 */
import type { MeetingHubPlugin } from '@swarmai/meeting-hub-sdk';
export declare const pptxReader: MeetingHubPlugin;
//# sourceMappingURL=index.d.ts.map