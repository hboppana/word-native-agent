const PREVIEW_TAG = 'WordAgentPreview';
const TARGET_TAG = 'WordAgentTarget';
const PREVIEW_MARKER_TEXT = '[Word Agent preview - not applied]';

export function isBrowserWordHost() {
  return Office?.context?.platform === Office.PlatformType?.OfficeOnline;
}

function getHiddenAppearanceValue() {
  return Word?.ContentControlAppearance?.hidden || 'Hidden';
}

function clearHighlight(font) {
  font.highlightColor = null;
}

function hideControl(control) {
  try {
    control.appearance = getHiddenAppearanceValue();
  } catch {
    // Ignore appearance failures and still remove the tracking metadata.
  }

  try {
    control.tag = '';
    control.title = '';
  } catch {
    // Ignore metadata cleanup failures.
  }
}

async function clearControlsByTag(context, tag, keepContent = false) {
  const controls = context.document.contentControls.getByTag(tag);
  controls.load('items/id');
  await context.sync();

  for (const control of controls.items) {
    try {
      if (isBrowserWordHost()) {
        if (!keepContent) {
          control.clear();
        }
        hideControl(control);
        continue;
      }

      control.delete(keepContent);
    } catch {
      // Best effort cleanup; continue removing remaining controls.
    }
  }
}

async function clearAllPreviewArtifacts(context) {
  await clearControlsByTag(context, PREVIEW_TAG, false);
  await clearControlsByTag(context, TARGET_TAG, true);
  await scrubPreviewMarkerText(context);
}

async function scrubPreviewMarkerText(context) {
  const markers = context.document.body.search(PREVIEW_MARKER_TEXT, {
    matchCase: true,
    matchWholeWord: false
  });
  markers.load('items');
  await context.sync();

  for (const marker of markers.items) {
    marker.insertText('', Word.InsertLocation.replace);
  }
}

export async function readSelectionContext() {
  return Word.run(async (context) => {
    const selection = context.document.getSelection();
    const html = selection.getHtml();
    const paragraphs = selection.paragraphs;

    selection.load(['text']);
    selection.font.load(['bold', 'italic', 'name', 'size', 'color']);
    paragraphs.load('items/text');

    await context.sync();

    return {
      selectedText: selection.text || '',
      selectedHtml: html.value || '',
      paragraphTexts: paragraphs.items.map((paragraph) => paragraph.text).filter(Boolean),
      formatting: {
        bold: selection.font.bold,
        italic: selection.font.italic,
        name: selection.font.name,
        size: selection.font.size,
        color: selection.font.color
      }
    };
  });
}

export async function replaceSelection(replacementText) {
  return Word.run(async (context) => {
    const selection = context.document.getSelection();
    selection.insertText(replacementText, Word.InsertLocation.replace);
    clearHighlight(selection.font);
    await context.sync();
  });
}

export async function showPreviewInDocument(replacementText) {
  return Word.run(async (context) => {
    if (isBrowserWordHost()) {
      await scrubPreviewMarkerText(context);
      await context.sync();
      return;
    }

    await clearAllPreviewArtifacts(context);

    const selection = context.document.getSelection();
    selection.load('text');
    await context.sync();

    if (!selection.text || !selection.text.trim()) {
      throw new Error('Select text in Word before generating a preview.');
    }

    const targetControl = selection.insertContentControl();
    targetControl.tag = TARGET_TAG;
    targetControl.title = 'Word Agent target';

    const previewText = `\n${PREVIEW_MARKER_TEXT}\n${replacementText}\n`;
    const previewRange = targetControl.getRange('After').insertText(previewText, Word.InsertLocation.after);
    previewRange.font.highlightColor = '#FFF59D';

    const previewControl = previewRange.insertContentControl();
    previewControl.tag = PREVIEW_TAG;
    previewControl.title = 'Word Agent preview';

    await context.sync();
  });
}

export async function clearPreviewInDocument() {
  return Word.run(async (context) => {
    if (isBrowserWordHost()) {
      await scrubPreviewMarkerText(context);
      await context.sync();
      return;
    }

    await clearAllPreviewArtifacts(context);
    await context.sync();
  });
}

export async function applySuggestionToTarget(replacementText) {
  return Word.run(async (context) => {
    if (isBrowserWordHost()) {
      const selection = context.document.getSelection();
      selection.insertText(replacementText, Word.InsertLocation.replace);
      clearHighlight(selection.font);
      await scrubPreviewMarkerText(context);
      await context.sync();
      return;
    }

    const targets = context.document.contentControls.getByTag(TARGET_TAG);
    targets.load('items/id');
    await context.sync();

    if (targets.items.length === 0) {
      const selection = context.document.getSelection();
      selection.insertText(replacementText, Word.InsertLocation.replace);
      clearHighlight(selection.font);
      await clearAllPreviewArtifacts(context);
      await context.sync();
      return;
    }

    const latestTarget = targets.items[targets.items.length - 1];
    latestTarget.insertText(replacementText, Word.InsertLocation.replace);
    clearHighlight(latestTarget.font);
    if (isBrowserWordHost()) {
      hideControl(latestTarget);
    }
    await clearAllPreviewArtifacts(context);
    await context.sync();
  });
}
