/**
 * Built-in plugin — pptx-reader.
 *
 * Extracts per-slide text and speaker notes from .pptx artefacts. PPTX
 * is a zip of XML — we use `unzipper` to walk slides and a tiny XML
 * regex pass to pull <a:t> text runs and notesSlide content.
 *
 * Dependency: `unzipper`.
 */

import type { ArtefactInput, MeetingHubPlugin, PluginResult } from '@swarmai/meeting-hub-sdk';

interface SlideExtraction {
  index: number;
  text: string;
  notes?: string;
}

export const pptxReader: MeetingHubPlugin = {
  manifest: {
    id: 'pptx-reader',
    version: '1.0.0',
    description: 'Extract per-slide text and speaker notes from .pptx artefacts.',
    author: 'SwarmAI Meeting Hub built-in',
    handles: ['artefact-shared'],
    mimeTypes: ['application/vnd.openxmlformats-officedocument.presentationml.presentation'],
    fileExtensions: ['.pptx'],
    trusted: true,
  },

  init() {
    /* no-op */
  },

  async onArtefactShared(input: ArtefactInput): Promise<PluginResult> {
    const { fetchBytes, logger, label } = input;

    let unzipper: typeof import('unzipper');
    try {
      unzipper = await import('unzipper');
    } catch (err) {
      logger.error('unzipper import failed; install dependency', {
        error: err instanceof Error ? err.message : String(err),
      });
      return { warnings: ['unzipper not installed'] };
    }

    const bytes = await fetchBytes();
    let directory: Awaited<ReturnType<typeof unzipper.Open.buffer>>;
    try {
      directory = await unzipper.Open.buffer(bytes);
    } catch (err) {
      return { warnings: [`PPTX unzip failed: ${err instanceof Error ? err.message : String(err)}`] };
    }

    const slidesById = new Map<number, SlideExtraction>();

    for (const file of directory.files) {
      const slideMatch = /^ppt\/slides\/slide(\d+)\.xml$/.exec(file.path);
      const notesMatch = /^ppt\/notesSlides\/notesSlide(\d+)\.xml$/.exec(file.path);
      if (!slideMatch && !notesMatch) continue;
      const idx = Number((slideMatch ?? notesMatch)![1]);
      const xml = (await file.buffer()).toString('utf8');
      const text = extractTextRuns(xml);
      const slide = slidesById.get(idx) ?? { index: idx, text: '' };
      if (slideMatch) slide.text = text;
      else slide.notes = text;
      slidesById.set(idx, slide);
    }

    const slides = [...slidesById.values()].sort((a, b) => a.index - b.index);
    const textParts = slides.map((s) => {
      const head = `## Slide ${s.index}\n${s.text}`;
      return s.notes ? `${head}\n\n_Notes:_ ${s.notes}` : head;
    });

    return {
      extractedText: textParts.join('\n\n'),
      extractedJson: { slides },
      pageCount: slides.length,
      summary: `Presentation "${label ?? 'untitled'}" indexed: ${slides.length} slide(s).`,
    };
  },
};

/**
 * Pull text from <a:t>…</a:t> runs. PPTX is XML, but we deliberately
 * avoid pulling in a full XML parser for one shape — the runs are
 * cheap to extract via regex and the cost of a malformed match is just
 * a slightly noisier transcript, never a crash.
 */
function extractTextRuns(xml: string): string {
  const out: string[] = [];
  const re = /<a:t[^>]*>([^<]*)<\/a:t>/g;
  let m: RegExpExecArray | null;
  while ((m = re.exec(xml)) !== null) {
    if (m[1]) out.push(decodeXmlEntities(m[1]));
  }
  return out.join(' ').replace(/\s+/g, ' ').trim();
}

function decodeXmlEntities(s: string): string {
  return s
    .replace(/&amp;/g, '&')
    .replace(/&lt;/g, '<')
    .replace(/&gt;/g, '>')
    .replace(/&quot;/g, '"')
    .replace(/&apos;/g, "'");
}
