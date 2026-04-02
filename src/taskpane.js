import { applySuggestionToTarget, clearPreviewInDocument, readSelectionContext, replaceSelection, showPreviewInDocument } from './word.js';

const state = {
  latestSuggestion: null,
  latestSelection: null
};

const elements = {
  instruction: document.getElementById('instruction'),
  pinButton: document.getElementById('pin-button'),
  rewriteButton: document.getElementById('rewrite-button'),
  acceptButton: document.getElementById('accept-button'),
  rejectButton: document.getElementById('reject-button'),
  status: document.getElementById('status'),
  originalText: document.getElementById('original-text'),
  proposedText: document.getElementById('proposed-text'),
  summary: document.getElementById('summary')
};

function setStatus(message, mode = 'info') {
  elements.status.textContent = message;
  elements.status.dataset.mode = mode;
}

function formatError(error, fallbackMessage) {
  if (!(error instanceof Error)) {
    return fallbackMessage;
  }

  const location = error.debugInfo?.errorLocation;
  return location ? `${error.message} (${location})` : error.message;
}

function setPreview({ original, proposed, summary }) {
  elements.originalText.textContent = original || 'Nothing selected yet.';
  elements.originalText.classList.toggle('empty', !original);
  elements.proposedText.textContent = proposed || 'Waiting for a suggestion.';
  elements.proposedText.classList.toggle('empty', !proposed);
  elements.summary.textContent = summary || 'The model output will appear here.';
}

function resetSuggestion() {
  state.latestSuggestion = null;
  state.latestSelection = null;
  elements.acceptButton.disabled = true;
  elements.rejectButton.disabled = true;
}

function isBrowserWordHost() {
  return Office?.context?.platform === Office.PlatformType?.OfficeOnline;
}

function saveDocument() {
  return new Promise((resolve, reject) => {
    if (!Office?.context?.document?.saveAsync || isBrowserWordHost()) {
      resolve();
      return;
    }

    Office.context.document.saveAsync((result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        resolve();
        return;
      }

      const message = result.error?.message || 'Word could not save the document.';
      if (/isn't supported by Word in a browser/i.test(message)) {
        resolve();
        return;
      }

      reject(new Error(message));
    });
  });
}

async function openWithWord() {
  try {
    if (!Office?.addin?.setStartupBehavior || !Office?.addin?.showAsTaskpane) {
      setStatus('This Word version does not support opening the pane automatically.', 'error');
      return;
    }

    await Office.addin.setStartupBehavior(Office.StartupBehavior.load);
    await Office.addin.showAsTaskpane();
    setStatus('Word will open this pane with the document from now on.');
  } catch (error) {
    setStatus(formatError(error, 'Could not enable automatic opening.'), 'error');
  }
}

async function restoreEmbeddedPane() {
  try {
    if (!Office?.addin?.getStartupBehavior || !Office?.addin?.showAsTaskpane) {
      return;
    }

    const startupBehavior = await Office.addin.getStartupBehavior();
    if (startupBehavior === Office.StartupBehavior.load) {
      await Office.addin.showAsTaskpane();
    }
  } catch {
    // Best effort only. If the host does not support startup behavior yet,
    // the pane still works when opened from the ribbon.
  }
}

async function generateEdit() {
  try {
    setStatus('Reading the current Word selection...');
    await clearPreviewInDocument();
    resetSuggestion();

    const context = await readSelectionContext();
    if (!context.selectedText.trim()) {
      setPreview({ original: '', proposed: '', summary: 'Select text in Word first.' });
      setStatus('No text selected.', 'error');
      return;
    }

    const instruction = elements.instruction.value.trim();
    if (!instruction) {
      setStatus('Add an instruction before generating an edit.', 'error');
      return;
    }

    state.latestSelection = context;
    setPreview({ original: context.selectedText, proposed: 'Generating a replacement...', summary: 'Waiting for the model.' });
    setStatus('Calling the AI backend...');

    const response = await fetch('/api/rewrite', {
      method: 'POST',
      headers: {
        'Content-Type': 'application/json'
      },
      body: JSON.stringify({ instruction, context })
    });

    const payload = await response.json();
    if (!response.ok) {
      throw new Error(payload.error || 'The rewrite request failed.');
    }

    state.latestSuggestion = payload;
    setPreview({
      original: context.selectedText,
      proposed: payload.replacement,
      summary: payload.summary || 'Ready to apply.'
    });
    await showPreviewInDocument(payload.replacement);
    elements.acceptButton.disabled = false;
    elements.rejectButton.disabled = false;
    setStatus(
      isBrowserWordHost()
        ? 'Preview is shown in the pane. Keep the same text selected in Word, then Accept to apply it.'
        : 'Preview highlighted in Word. Accept to apply or Reject to remove it.'
    );
  } catch (error) {
    setStatus(formatError(error, 'Unexpected error.'), 'error');
  }
}

async function acceptSuggestion() {
  if (!state.latestSuggestion) {
    return;
  }

  const replacementText = state.latestSuggestion.replacement;
  try {
    setStatus('Applying the edit to Word...');
    if (isBrowserWordHost()) {
      const liveContext = await readSelectionContext();
      if (liveContext.selectedText !== (state.latestSelection?.selectedText || '')) {
        throw new Error('In Word for the browser, keep the original text selected before clicking Accept.');
      }
    }

    try {
      await applySuggestionToTarget(replacementText);
    } catch {
      // Fall back to replacing the active selection if the tagged target
      // became unavailable (for example after host-side document refresh).
      await replaceSelection(replacementText);
      await clearPreviewInDocument();
    }

    await saveDocument();

    setPreview({
      original: replacementText,
      proposed: '',
      summary: 'Suggestion applied to the document.'
    });
    setStatus('Edit applied and preview cleared.');
    resetSuggestion();
  } catch (error) {
    setStatus(formatError(error, 'Could not apply the edit.'), 'error');
  }
}

async function rejectSuggestion() {
  const originalText = state.latestSelection?.selectedText || '';
  try {
    await clearPreviewInDocument();
  } catch {
    // The UI state still resets if cleanup fails.
  }
  resetSuggestion();
  setPreview({
    original: originalText,
    proposed: '',
    summary: 'Suggestion rejected. The document was not changed.'
  });
  setStatus('Suggestion rejected.');
}

Office.onReady(() => {
  elements.pinButton.addEventListener('click', openWithWord);
  elements.rewriteButton.addEventListener('click', generateEdit);
  elements.acceptButton.addEventListener('click', acceptSuggestion);
  elements.rejectButton.addEventListener('click', rejectSuggestion);
  restoreEmbeddedPane();
  setStatus('Ready. Select text in Word and ask for an edit.');
});
