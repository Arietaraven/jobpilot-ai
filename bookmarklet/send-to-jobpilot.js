/**
 * JobPilot AI — Browser Bookmarklet
 * Captures the current job posting URL and visible DOM text, then sends a POST
 * payload to the n8n webhook for AI scoring and packet generation.
 */
(function () {
  const url = window.location.href;
  const detailEl = document.querySelector(
    '[data-automation="jobDetailsPage"],[data-automation="splitModeJobDetails"],main,article'
  );
  const rawText = (detailEl ? detailEl.innerText : document.body.innerText) || "";
  const text = rawText.replace(/\s+/g, " ").trim().slice(0, 15000);

  fetch("YOUR_N8N_WEBHOOK_URL", {
    method: "POST",
    headers: { "Content-Type": "application/json" },
    body: JSON.stringify({
      job_url: url,
      page_text: text
    })
  })
    .then((r) => {
      if (!r.ok) throw new Error("HTTP " + r.status);
      alert("Sent to JobPilot AI!");
    })
    .catch((e) => alert("Failed to send: " + e.message));
})();

/*
javascript:(function(){const url=window.location.href;const detailEl=document.querySelector('[data-automation="jobDetailsPage"],[data-automation="splitModeJobDetails"],main,article');const rawText=(detailEl?detailEl.innerText:document.body.innerText)||"";const text=rawText.replace(/\s+/g," ").trim().slice(0,15000);fetch("YOUR_N8N_WEBHOOK_URL",{method:"POST",headers:{"Content-Type":"application/json"},body:JSON.stringify({job_url:url,page_text:text})}).then(r=>{if(!r.ok)throw new Error("HTTP "+r.status);alert("Sent to JobPilot AI!");}).catch(e=>alert("Failed to send: "+e.message));})();
*/
