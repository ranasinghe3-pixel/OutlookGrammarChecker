let currentEmailText = "";
let lastCheckedText = "";
let autoCheckInterval = null;

Office.onReady((info) => {
  if (info.host === Office.HostType.Outlook) {
    document.getElementById("check-btn").onclick = () => checkGrammar(true);
    document.getElementById("polish-btn").onclick = polishForBusiness;
    document.getElementById("save-key-btn").onclick = saveApiKey;

    // Reset and re-check whenever your dad opens a different draft
    Office.context.mailbox.addHandlerAsync(Office.EventType.ItemChanged, () => {
      lastCheckedText = "";
      document.getElementById("results").innerHTML = "";
      document.getElementById("ai-results").innerHTML = "";
      checkGrammar(true);
    });
    
    // Load saved API key if present
    const savedKey = localStorage.getItem("gemini_api_key");
    if (savedKey) {
      document.getElementById("api-key-input").value = savedKey;
      document.getElementById("key-status").textContent = "API key saved on this device.";
    }

    // Set up auto-check toggle
    const autoCheckbox = document.getElementById("auto-check");
    autoCheckbox.onchange = () => {
      if (autoCheckbox.checked) startAutoCheck();
      else stopAutoCheck();
    };

    // Start auto-checking immediately
    startAutoCheck();
  }
});

function startAutoCheck() {
  if (autoCheckInterval) clearInterval(autoCheckInterval);
  // Poll every 5 seconds; only calls API if text actually changed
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
    ? "Saved! You can now use Polish for Business."
    : "API key cleared.";
}

function checkGrammar(forceCheck) {
  const statusEl = document.getElementById("status");
  const resultsEl = document.getElementById("results");

  Office.context.mailbox.item.body.getAsync(
    Office.CoercionType.Text,
    async (result) => {
      if (result.status !== Office.AsyncResultStatus.Succeeded) return;

      const text = result.value;
      // Skip if empty or unchanged during background auto-check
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

    const msg = document.createElement("div");
    msg.className = "card-msg";
    msg.innerHTML = `<span class="bad-text">${escapeHtml(badWord)}</span> — ${escapeHtml(match.message)}`;
    card.appendChild(msg);

    match.replacements.slice(0, 3).forEach((rep) => {
      const btn = document.createElement("button");
      btn.className = "fix-btn";
      btn.textContent = rep.value;
      btn.onclick = () => applyFix(badWord, rep.value);
      card.appendChild(btn);
    });

    resultsEl.appendChild(card);
  });
}

function applyFix(badWord, replacement) {
  const updatedText = currentEmailText.replace(badWord, replacement);
  Office.context.mailbox.item.body.setAsync(
    updatedText,
    { coercionType: Office.CoercionType.Text },
    (result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        checkGrammar(true);
      }
    }
  );
}

async function polishForBusiness() {
  const statusEl = document.getElementById("status");
  const aiResultsEl = document.getElementById("ai-results");
  const apiKey = localStorage.getItem("gemini_api_key");

  if (!apiKey) {
    statusEl.textContent = "Open 'AI Settings' at the bottom and paste your Gemini API key first.";
    return;
  }

  Office.context.mailbox.item.body.getAsync(
    Office.CoercionType.Text,
    async (result) => {
      if (result.status !== Office.AsyncResultStatus.Succeeded) return;
      const text = result.value.trim();
      if (!text) {
        statusEl.textContent = "Write something in your email first.";
        return;
      }

      statusEl.textContent = "Polishing for business tone...";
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
                  text: `Rewrite the following email to be clear, polite, and professional for a business context. Improve phrasing and flow while keeping the exact original meaning and any sign-off. Return ONLY the rewritten email text with no extra commentary or markdown:\n\n${text}`
                }]
              }]
            })
          }
        );

        const data = await response.json();
        const rewritten = data.candidates?.[0]?.content?.parts?.[0]?.text?.trim();

        if (!rewritten) {
          statusEl.textContent = "AI returned an error. Check your API key.";
          return;
        }

        statusEl.textContent = "Business rewrite ready:";
        const card = document.createElement("div");
        card.className = "ai-card";
        card.innerHTML = `
          <div style="font-weight:600; font-size:13px; color:#5c2d91;">Suggested Business Rewrite</div>
          <div class="ai-preview">${escapeHtml(rewritten)}</div>
        `;

        const applyBtn = document.createElement("button");
        applyBtn.className = "fix-btn";
        applyBtn.textContent = "Replace Email with This";
        applyBtn.onclick = () => {
          Office.context.mailbox.item.body.setAsync(
            rewritten,
            { coercionType: Office.CoercionType.Text },
            () => {
              aiResultsEl.innerHTML = "";
              checkGrammar(true);
            }
          );
        };

        card.appendChild(applyBtn);
        aiResultsEl.appendChild(card);
      } catch (err) {
        statusEl.textContent = "Failed to connect to Gemini API.";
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
