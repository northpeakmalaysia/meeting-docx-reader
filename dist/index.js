/**
 * Built-in plugin — docx-reader.
 *
 * Extracts text from .docx artefacts using `mammoth`. Strips formatting
 * but keeps paragraph + heading boundaries (mammoth's "rawText" output).
 *
 * Dependency: `mammoth` (~700KB).
 */
export const docxReader = {
    manifest: {
        id: 'docx-reader',
        version: '1.0.0',
        description: 'Extract text from .docx (Word) artefacts shared in meetings.',
        author: 'SwarmAI Meeting Hub built-in',
        handles: ['artefact-shared'],
        mimeTypes: ['application/vnd.openxmlformats-officedocument.wordprocessingml.document'],
        fileExtensions: ['.docx'],
        trusted: true,
    },
    init() {
        /* no-op */
    },
    async onArtefactShared(input) {
        const { fetchBytes, logger, label, sizeBytes } = input;
        const maxBytes = 25 * 1024 * 1024;
        if (sizeBytes > maxBytes) {
            return { warnings: [`DOCX skipped: ${sizeBytes} bytes exceeds ${maxBytes}-byte cap`] };
        }
        let mammoth;
        try {
            mammoth = await import('mammoth');
        }
        catch (err) {
            logger.error('mammoth import failed; install dependency', {
                error: err instanceof Error ? err.message : String(err),
            });
            return { warnings: ['mammoth not installed'] };
        }
        const bytes = await fetchBytes();
        let extracted;
        try {
            extracted = await mammoth.extractRawText({ buffer: bytes });
        }
        catch (err) {
            return { warnings: [`DOCX parse failed: ${err instanceof Error ? err.message : String(err)}`] };
        }
        const text = extracted.value.trim();
        const warnings = extracted.messages
            .filter((m) => m.type === 'warning' || m.type === 'error')
            .map((m) => m.message);
        const summary = `DOCX "${label ?? 'untitled'}" indexed: ${text.length} characters extracted.`;
        return {
            extractedText: text,
            summary,
            ...(warnings.length > 0 ? { warnings } : {}),
        };
    },
};
//# sourceMappingURL=index.js.map