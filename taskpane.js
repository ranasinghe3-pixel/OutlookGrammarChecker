let currentEmailText = "";
let lastCheckedText = "";
let autoCheckInterval = null;

const TONE_PROMPTS = {
  professional: "clear, polite, and professional for a standard business email",
  concise: "short, direct, and to the point while staying polite—remove fluff",
  friendly: "warm, approachable, and collaborative while still appropriate for work",
  formal: "polished, executive-level, and formal for senior leadership or clients"
};

Office.onReady((info) => {
  if (info.host === Office.HostType.Outlook) {
    document.getElementById("check-btn").onclick = () => checkGrammar(true);
    document.getElementById("rephrase-btn").onclick = rephraseSentences;
    document.getElementById("polish-btn").onclick = polishEmail;
    document.getElementById("save-key-btn").onclick = saveApiKey;

    Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, () => {
      lastCheckedText = "";
      document.getElementById("results").innerHTML = "";
      document.getElementById("rephrase-results").innerHTML = "";
      document.getElementById("ai-results").innerHTML = "";
      checkGrammar(true);
    });

    const savedKey = localStorage.getItem("gemini_api_key");
    if (savedKey) {
      document.getElementById("api-key-input").value = savedKey;
      document.getElementById("key-status").textContent = "API key saved on this device.";
    }

    const autoCheckbox = document.getElementById("auto-check");
    autoCheckbox.onchange = () => {
      if (autoCheckbox.checked) startAutoCheck();
      else stopAutoCheck();
    };

    startAutoCheck();
  }
});

function startAutoCheck() {
  if (autoCheckInterval) clearInterval(autoCheckInterval);
  autoCheckInterval = setInterval(() => checkGrammar(false), 5000);
}

function stopAutoCheck() {
  if (autoCheckInterval) clearInterval(autoCheckInterval);
  autoCheckInterval = null;
}

function saveApiKey() {
  const key = document.getElementById("api-key-input").value.trim();
  localStorage.setItem("gemini_api_key", key);
  document.getElementById("key-status").textContent = key
    ? "Saved! AI features are ready."
    : "API key cleared.";
}

// Translates raw API errors into simple, plain-English reasons
function getFriendlyAiError(httpStatus, data, networkError) {
  if (networkError) {
    return "Couldn't reach the AI server. Check your internet connection and try again.";
  }
  const apiMsg = data?.error?.message || "";
  if (httpStatus === 400 && apiMsg.toLowerCase().includes("api key")) {
    return "Your Gemini API key looks invalid. Open AI Settings at the bottom and re-paste it.";
  }
  if (httpStatus === 403) {
    return "Access denied: this API key doesn't have permission to use Gemini.";
  }
  if (httpStatus === 429) {
    return "Free AI limit reached (too many requests). Wait 30–60 seconds and try again.";
  }
  if (httpStatus === 500 || httpStatus === 503) {
    return "Google's AI servers are temporarily overloaded. Try again in a moment.";
  }
  if (data?.candidates?.[0]?.finishReason === "SAFETY") {
    return "The AI blocked this request because its safety filter flagged part of the text.";
  }
  return `AI error (${httpStatus || "unknown"}): ${apiMsg || "Unexpected empty response."}`;
}

function showAiError(containerId, message) {
  const el = document.getElementById(containerId);
  el.innerHTML = `<div class="error-banner"><strong>AI Issue:</strong> ${escapeHtml(message)}</div>`;
}

function checkGrammar(forceCheck) {
  const statusEl = document.getElementById("status");

  Office.context.mailbox.item.body.getAsync(
    Office.CoercionType.Text,
    async (result) => {
      if (result.status !== Office.AsyncResultStatus.Succeeded) return;

      const text = result.value;
      if (!text.trim()) {
        if (forceCheck) statusEl.textContent = "Your email is empty.";
        return;
      }
      if (!forceCheck && text === lastCheckedText) return;

      currentEmailText = text;
      lastCheckedText = text;
      statusEl.textContent = "Checking grammar...";

      try {
        const params = new URLSearchParams();
        params.append("text", currentEmailText);
        params.append("language", "en-US");

        const response = await fetch("https://api.languagetool.org/v2/check", {
          method: "POST",
          headers: { "Content-Type": "application/x-www-form-urlencoded" },
          body: params.toString(),
        });

        const data = await response.json();
        renderSuggestions(data.matches);
      } catch (err) {
        statusEl.textContent = "Could not reach grammar service.";
        console.error(err);
      }
    }
  );
}

// Grammar cards: FIXES appear ABOVE the error text
function renderSuggestions(matches) {
  const statusEl = document.getElementById("status");
  const resultsEl = document.getElementById("results");
  resultsEl.innerHTML = "";

  if (!matches || matches.length === 0) {
    statusEl.textContent = "Looks great! No grammar issues found.";
    return;
  }

  statusEl.textContent = `Found ${matches.length} grammar suggestion(s):`;

  matches.forEach((match) => {
    const badWord = currentEmailText.substring(
      match.offset,
      match.offset + match.length
    );

    const card = document.createElement("div");
    card.className = "card";

    // 1. Fixes on TOP
    const fixBox = document.createElement("div");
    fixBox.className = "fix-container";
    match.replacements.slice(0, 3).forEach((rep) => {
      const btn = document.createElement("button");
      btn.className = "fix-btn";
      btn.textContent = rep.value;
      btn.onclick = () => applyFix(badWord, rep.value);
      fixBox.appendChild(btn);
    });
    if (fixBox.children.length > 0) card.appendChild(fixBox);

    // 2. Error & reason BELOW
    const msg = document.createElement("div");
    msg.className = "card-msg";
    msg.innerHTML = `<span class="bad-text">${escapeHtml(badWord)}</span> — ${escapeHtml(match.message)}`;
    card.appendChild(msg);

    resultsEl.appendChild(card);
  });
}

// Sentence & wording rephraser using Gemini JSON output
async function rephraseSentences() {
  const statusEl = document.getElementById("status");
  const rephraseEl = document.getElementById("rephrase-results");
  const apiKey = localStorage.getItem("gemini_api_key");

  if (!apiKey) {
    showAiError("rephrase-results", "Open 'AI Settings' at the bottom and paste your Gemini API key first.");
    return;
  }

  const toneKey = document.getElementById("tone-select").value;
  const toneDesc = TONE_PROMPTS[toneKey];

  Office.context.mailbox.item.body.getAsync(
    Office.CoercionType.Text,
    async (result) => {
      if (result.status !== Office.AsyncResultStatus.Succeeded) return;
      const text = result.value.trim();
      if (!text) {
        statusEl.textContent = "Write something in your email first.";
        return;
      }

      statusEl.textContent = "Checking wording & sentences...";
      rephraseEl.innerHTML = "";

      try {
        const response = await fetch(
          `https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key=${apiKey}`,
          {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({
              generationConfig: { responseMimeType: "application/json" },
              contents: [{
                parts: [{
                  text: `Review the following email for awkward wording, wordiness, or sentences that could be phrased better in a ${toneDesc} tone.
Return a JSON array of up to 5 improvements. Each item must have:
- "original": the exact sentence or phrase from the email (must match the email text character-for-character)
- "options": an array of 1 to 2 better ways to phrase that full sentence or wording
- "reason": a very short plain-English reason (max 10 words)
If the email already reads well, return [].

Email:
${text}`
                }]
              }]
            })
          }
        );

        const data = await response.json();
        if (!response.ok) {
          statusEl.textContent = "Rephrase failed.";
          showAiError("rephrase-results", getFriendlyAiError(response.status, data, false));
          return;
        }

        const rawJson = data.candidates?.[0]?.content?.parts?.[0]?.text?.trim();
        if (!rawJson) {
          statusEl.textContent = "Rephrase failed.";
          showAiError("rephrase-results", getFriendlyAiError(response.status, data, false));
          return;
        }

        const items = JSON.parse(rawJson.replace(/```json|```/g, "").trim());
        if (!Array.isArray(items) || items.length === 0) {
          statusEl.textContent = "Your wording already looks strong!";
          return;
        }

        statusEl.textContent = `Found ${items.length} phrasing improvement(s):`;

        items.forEach((item) => {
          const card = document.createElement("div");
          card.className = "card rephrase-card";

          // 1. Rephrase buttons on TOP
          const fixBox = document.createElement("div");
          fixBox.className = "fix-container";
          (item.options || []).slice(0, 2).forEach((opt) => {
            const btn = document.createElement("button");
            btn.className = "fix-btn block-btn";
            btn.textContent = opt;
            btn.onclick = () => {
              applyFix(item.original, opt);
              card.remove();
            };
            fixBox.appendChild(btn);
          });
          card.appendChild(fixBox);

          // 2. Original sentence & reason BELOW
          const msg = document.createElement("div");
          msg.className = "card-msg";
          msg.innerHTML = `<span class="bad-text">${escapeHtml(item.original)}</span><br>${escapeHtml(item.reason || "Clearer phrasing")}`;
          card.appendChild(msg);

          rephraseEl.appendChild(card);
        });
      } catch (err) {
        statusEl.textContent = "Rephrase failed.";
        showAiError("rephrase-results", getFriendlyAiError(null, null, true));
        console.error(err);
      }
    }
  );
}

// Preserves HTML formatting (bold, links, signatures) when applying fixes
function applyFix(originalText, replacement) {
  Office.context.mailbox.item.body.getAsync(
    Office.CoercionType.Html,
    (result) => {
      if (result.status !== Office.AsyncResultStatus.Succeeded) return;

      const updatedHtml = result.value.replace(originalText, replacement);
      Office.context.mailbox.item.body.setAsync(
        updatedHtml,
        { coercionType: Office.CoercionType.Html },
        (setResult) => {
          if (setResult.status === Office.AsyncResultStatus.Succeeded) {
            checkGrammar(true);
          }
        }
      );
    }
  );
}

function formatTextAsHtml(text) {
  const paragraphs = text.split(/\n\s*\n/);
  return paragraphs
    .map((p) => {
      const lines = escapeHtml(p.trim()).replace(/\n/g, "<br>");
      return `<p style="margin: 0 0 12px 0; font-family: Calibri, 'Segoe UI', Arial, sans-serif; font-size: 11pt; color: #000000;">${lines}</p>`;
    })
    .join("");
}

async function copyFormattedText(plainText, htmlText, buttonEl) {
  try {
    const htmlBlob = new Blob([htmlText], { type: "text/html" });
    const textBlob = new Blob([plainText], { type: "text/plain" });
    await navigator.clipboard.write([
      new ClipboardItem({ "text/html": htmlBlob, "text/plain": textBlob }),
    ]);
    buttonEl.textContent = "Copied!";
  } catch (err) {
    await navigator.clipboard.writeText(plainText);
    buttonEl.textContent = "Copied!";
  }
  setTimeout(() => {
    buttonEl.textContent = "Copy";
  }, 2000);
}

async function polishEmail() {
  const statusEl = document.getElementById("status");
  const aiResultsEl = document.getElementById("ai-results");
  const apiKey = localStorage.getItem("gemini_api_key");

  if (!apiKey) {
    showAiError("ai-results", "Open 'AI Settings' at the bottom and paste your Gemini API key first.");
    return;
  }

  const toneSelect = document.getElementById("tone-select");
  const toneLabel = toneSelect.options[toneSelect.selectedIndex].text;
  const toneDesc = TONE_PROMPTS[toneSelect.value];

  Office.context.mailbox.item.body.getAsync(
    Office.CoercionType.Text,
    async (result) => {
      if (result.status !== Office.AsyncResultStatus.Succeeded) return;
      const text = result.value.trim();
      if (!text) {
        statusEl.textContent = "Write something in your email first.";
        return;
      }

      statusEl.textContent = `Polishing (${toneLabel})...`;
      aiResultsEl.innerHTML = "";

      try {
        const response = await fetch(
          `https://generativelanguage.googleapis.com/v1beta/models/gemini-2.5-flash:generateContent?key=${apiKey}`,
          {
            method: "POST",
            headers: { "Content-Type": "application/json" },
            body: JSON.stringify({
              contents: [{
                parts: [{
                  text: `Rewrite the following email so it is ${toneDesc}. Use proper business email paragraph spacing (greeting, body paragraphs, sign-off). Keep the exact original meaning. Return ONLY the rewritten email text with no extra commentary or markdown:\n\n${text}`
                }]
              }]
            })
          }
        );

        const data = await response.json();
        if (!response.ok) {
          statusEl.textContent = "Polish failed.";
          showAiError("ai-results", getFriendlyAiError(response.status, data, false));
          return;
        }

        const rewritten = data.candidates?.[0]?.content?.parts?.[0]?.text?.trim();
        if (!rewritten) {
          statusEl.textContent = "Polish failed.";
          showAiError("ai-results", getFriendlyAiError(response.status, data, false));
          return;
        }

        const formattedHtml = formatTextAsHtml(rewritten);

        statusEl.textContent = `${toneLabel} rewrite ready:`;
        const card = document.createElement("div");
        card.className = "ai-card";
        card.innerHTML = `
          <div style="font-weight:600; font-size:13px; color:#5c2d91;">${escapeHtml(toneLabel)} Rewrite</div>
          <div class="ai-preview">${escapeHtml(rewritten)}</div>
        `;

        const applyBtn = document.createElement("button");
        applyBtn.className = "fix-btn";
        applyBtn.textContent = "Replace Email";
        applyBtn.onclick = () => {
          Office.context.mailbox.item.body.setAsync(
            formattedHtml,
            { coercionType: Office.CoercionType.Html },
            () => {
              aiResultsEl.innerHTML = "";
              checkGrammar(true);
            }
          );
        };

        const copyBtn = document.createElement("button");
        copyBtn.className = "fix-btn";
        copyBtn.style.backgroundColor = "#0078d4";
        copyBtn.textContent = "Copy";
        copyBtn.onclick = () => copyFormattedText(rewritten, formattedHtml, copyBtn);

        card.appendChild(applyBtn);
        card.appendChild(copyBtn);
        aiResultsEl.appendChild(card);
      } catch (err) {
        statusEl.textContent = "Polish failed.";
        showAiError("ai-results", getFriendlyAiError(null, null, true));
        console.error(err);
      }
    }
  );
}

function escapeHtml(str) {
  return str.replace(/[&<>"']/g, (m) => ({
    "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;"
  }[m]));
}
