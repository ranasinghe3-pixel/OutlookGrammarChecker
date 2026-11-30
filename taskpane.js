let currentEmailText = "";

Office.onReady((info) => {
  if (info.host === Office.HostType.Outlook) {
    document.getElementById("check-btn").onclick = checkGrammar;
  }
});

function checkGrammar() {
  const statusEl = document.getElementById("status");
  const resultsEl = document.getElementById("results");
  statusEl.textContent = "Reading email...";
  resultsEl.innerHTML = "";

  // 1. Read the email body as plain text
  Office.context.mailbox.item.body.getAsync(
    Office.CoercionType.Text,
    async (result) => {
      if (result.status !== Office.AsyncResultStatus.Succeeded) {
        statusEl.textContent = "Error reading email body.";
        return;
      }

      currentEmailText = result.value;
      if (!currentEmailText.trim()) {
        statusEl.textContent = "Your email is empty.";
        return;
      }

      statusEl.textContent = "Checking grammar...";

      try {
        // 2. Send text to LanguageTool's public API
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
        statusEl.textContent = "Failed to connect to grammar service.";
        console.error(err);
      }
    }
  );
}

function renderSuggestions(matches) {
  const statusEl = document.getElementById("status");
  const resultsEl = document.getElementById("results");

  if (!matches || matches.length === 0) {
    statusEl.textContent = "Looks great! No issues found.";
    return;
  }

  statusEl.textContent = `Found ${matches.length} suggestion(s):`;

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

    // Show up to 3 top replacement options
    const replacements = match.replacements.slice(0, 3);
    replacements.forEach((rep) => {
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
  // Replace the first occurrence of the mistake in the draft
  const updatedText = currentEmailText.replace(badWord, replacement);

  Office.context.mailbox.item.body.setAsync(
    updatedText,
    { coercionType: Office.CoercionType.Text },
    (result) => {
      if (result.status === Office.AsyncResultStatus.Succeeded) {
        // Re-run the check so offsets stay accurate
        checkGrammar();
      }
    }
  );
}

function escapeHtml(str) {
  return str.replace(/[&<>"']/g, (m) => ({
    "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;"
  }[m]));
}