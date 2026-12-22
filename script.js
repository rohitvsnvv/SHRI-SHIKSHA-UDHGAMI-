// script.js - Shri Shiksha Udgami Foundation (works on all pages)
document.addEventListener("DOMContentLoaded", function () {
  injectStyles();
  fixDuplicateContactId();
  initNavbar();
  initActiveNav();
  initLazyImages();
  initScrollTop();
  initSalesforceForms();
  initDonate();
});

var MOBILE_QUERY = "(max-width: 768px), (hover: none)";

// Foundation Contact Form Backend
// Google Apps Script

var SPREADSHEET_ID = "1UtXtnWxIXaFHyD71qGoHozY_Ps-6xbLNU2h-WgODFrA";

var SHEET_NAME = "Contact Leads";

var SALESFORCE_URL =
  "https://webto.salesforce.com/servlet/servlet.WebToLead?encoding=UTF-8";

var SALESFORCE_OID = "00DdM000006HKGb";

function doPost(e) {
  var lock = LockService.getScriptLock();

  try {
    lock.waitLock(15000);

    var data = e.parameter;

    // Validate required fields
    if (!data.first_name || !data.last_name || !data.email) {
      throw new Error("First Name, Last Name and Email are required.");
    }

    // Connect to Google Sheet
    var spreadsheet = SpreadsheetApp.openById(SPREADSHEET_ID);
    var sheet = spreadsheet.getSheetByName(SHEET_NAME);

    if (!sheet) {
      throw new Error("Contact Leads sheet not found.");
    }

    // Prevent spreadsheet formula injection
    function safeValue(value) {
      var text = String(value || "").trim();

      if (/^[=+\-@]/.test(text)) {
        return "'" + text;
      }

      return text;
    }

    // Save visitor information in Google Sheets first
    var row = sheet.getLastRow() + 1;

    sheet.getRange(row, 1, 1, 11).setValues([[
      new Date(),
      safeValue(data.first_name),
      safeValue(data.last_name),
      safeValue(data.email),
      safeValue(data.phone),
      safeValue(data.country),
      safeValue(data.state),
      safeValue(data.city),
      safeValue(data.description),
      "Pending",
      ""
    ]]);

    SpreadsheetApp.flush();

    // Prepare Salesforce Web-to-Lead data
    var salesforceData = {
      oid: SALESFORCE_OID,
      retURL: "https://rohitvsnvv.github.io/shrishiksha-udgami-foundation/thank-you.html",
      company: "Shri Shiksha Udgami Foundation",
      first_name: data.first_name,
      last_name: data.last_name,
      email: data.email,
      phone: data.phone || "",
      country: data.country || "",
      state: data.state || "",
      city: data.city || "",
      description: data.description || ""
    };

    var status = "Request Sent - Verify in Salesforce";
    var errorDetails = "";

    // Send the same information to Salesforce
    try {
      var response = UrlFetchApp.fetch(SALESFORCE_URL, {
        method: "post",
        payload: salesforceData,
        followRedirects: false,
        muteHttpExceptions: true
      });

      var responseCode = response.getResponseCode();

      if (responseCode === 200 ||
          responseCode === 302 ||
          responseCode === 303) {
        status = "Request Sent - Verify in Salesforce";
      } else {
        status = "Failed";
        errorDetails = "Salesforce HTTP Status: " + responseCode;
      }

    } catch (sfError) {
      status = "Failed";
      errorDetails = String(sfError);
    }

    // Update Salesforce status in Google Sheet
    sheet.getRange(row, 10).setValue(status);
    sheet.getRange(row, 11).setValue(errorDetails);

    SpreadsheetApp.flush();

    // Show submission result
    var message = status === "Failed"
      ? "Your information was saved in Google Sheets, but Salesforce submission needs attention. Please contact the foundation."
      : "Your information has been received. Thank you for contacting Shri Shiksha Udgami Foundation.";

    var redirect = status === "Failed"
      ? ""
      : '<meta http-equiv="refresh" content="3;url=https://rohitvsnvv.github.io/shrishiksha-udgami-foundation/thank-you.html">';

    return HtmlService.createHtmlOutput(
      '<!DOCTYPE html><html><head><meta charset="UTF-8">' +
      redirect +
      '<meta name="viewport" content="width=device-width, initial-scale=1">' +
      '<title>Form Submission</title></head>' +
      '<body style="font-family:Arial;text-align:center;padding:50px;">' +
      '<h2>Thank You!</h2><p>' + message + '</p>' +
      (status === "Failed"
        ? '<p>Please try again later or contact us.</p>'
        : '<p>Redirecting to confirmation page...</p>') +
      '</body></html>'
    );

  } catch (error) {
    return HtmlService.createHtmlOutput(
      '<h2>Submission Error</h2>' +
      '<p>Your request could not be processed. Please try again later.</p>'
    );

  } finally {
    if (lock.hasLock()) {
      lock.releaseLock();
    }
  }
}

/* Small CSS additions that style.css does not have */
function injectStyles() {
  var css = [
    "nav a.active{background:#003366;border-radius:4px}",
    ".nav-hamburger:hover{background:none}",
    "#scrollTopBtn{position:fixed;right:20px;bottom:20px;width:46px;height:46px;padding:0;",
    "border-radius:50%;background:#001f5b;color:#fff;font-size:22px;display:none;z-index:50}",
    "#scrollTopBtn:hover{background:#0055aa}",
    ".comment-list .comment{background:#fff;padding:10px 14px;border-radius:6px;margin-top:10px;",
    "box-shadow:0 1px 4px rgba(0,0,0,.15)}",
    ".comment-list .comment small{color:#777}"
  ].join("");
  var style = document.createElement("style");
  style.textContent = css;
  document.head.appendChild(style);
}

/* 1. Every page has id="contact" twice (comment section + footer).
      Rename the first one so the navbar "Contact" link goes to the footer. */
function fixDuplicateContactId() {
  var els = document.querySelectorAll('[id="contact"]');
  if (els.length > 1) els[0].id = "comments";
}

/* 2. Mobile hamburger menu (style.css already has the styles for it) */
function initNavbar() {
  var nav = document.querySelector("nav");
  if (!nav || nav.querySelector(".nav-links-wrapper")) return;

  var wrapper = document.createElement("div");
  wrapper.className = "nav-links-wrapper";
  while (nav.firstChild) wrapper.appendChild(nav.firstChild);

  var btn = document.createElement("button");
  btn.type = "button";
  btn.className = "nav-hamburger";
  btn.setAttribute("aria-label", "Toggle menu");
  btn.setAttribute("aria-expanded", "false");
  btn.innerHTML = "<span></span><span></span><span></span>";

  nav.appendChild(btn);
  nav.appendChild(wrapper);

  function closeMenu() {
    wrapper.classList.remove("nav-active");
    btn.setAttribute("aria-expanded", "false");
  }

  btn.addEventListener("click", function (e) {
    e.stopPropagation();
    var open = wrapper.classList.toggle("nav-active");
    btn.setAttribute("aria-expanded", open ? "true" : "false");
  });

  // Dropdown (Our Work): first tap opens, second tap opens the page
  wrapper.querySelectorAll(".dropdown").forEach(function (dd) {
    var trigger = dd.querySelector(":scope > a");
    var menu = dd.querySelector(".dropdown-content");
    if (!trigger || !menu) return;
    trigger.addEventListener("click", function (e) {
      if (window.matchMedia(MOBILE_QUERY).matches && !menu.classList.contains("dropdown-open")) {
        e.preventDefault();
        menu.classList.add("dropdown-open");
      }
    });
  });

  // Close menus when tapping outside or choosing a link
  document.addEventListener("click", function (e) {
    if (!nav.contains(e.target)) {
      closeMenu();
      nav.querySelectorAll(".dropdown-open").forEach(function (m) { m.classList.remove("dropdown-open"); });
    }
  });
  wrapper.querySelectorAll(".dropdown-content a, :scope > a").forEach(function (a) {
    a.addEventListener("click", closeMenu);
  });
  window.addEventListener("resize", function () {
    if (window.innerWidth > 768) closeMenu();
  });
}

/* 3. Highlight the current page in the navbar */
function initActiveNav() {
  var current = location.pathname.split("/").pop() || "ngo.html";
  document.querySelectorAll("nav a").forEach(function (a) {
    var href = a.getAttribute("href");
    if (href === current) {
      a.classList.add("active");
      var dd = a.closest(".dropdown");
      if (dd && dd.firstElementChild) dd.firstElementChild.classList.add("active");
    }
  });
}

/* 4. Lazy-load images (pages have many large PNGs) */
function initLazyImages() {
  document.querySelectorAll("img").forEach(function (img) {
    if (!img.closest("header") && !img.hasAttribute("loading")) img.loading = "lazy";
  });
}

/* 5. Back-to-top button */
function initScrollTop() {
  var btn = document.createElement("button");
  btn.id = "scrollTopBtn";
  btn.type = "button";
  btn.setAttribute("aria-label", "Back to top");
  btn.textContent = "↑";
  document.body.appendChild(btn);

  window.addEventListener("scroll", function () {
    btn.style.display = window.scrollY > 400 ? "block" : "none";
  });
  btn.addEventListener("click", function () {
    window.scrollTo({ top: 0, behavior: "smooth" });
  });
}

/* 6. Comment form (#contactForm). No backend, so comments are saved in this
      browser only (localStorage) and shown under the form. */

/* 7. Contact form: background me bhejo, form khali karo, usi page par raho */
function initSalesforceForms() {
  document.querySelectorAll('form[data-backend="foundation"]').forEach(function (form) {
    var last = form.querySelector("#last_name");
    if (last) last.required = true;
    var phone = form.querySelector("#phone");
    var btn = form.querySelector('button[type="submit"], input[type="submit"]');
    var label = btn ? (btn.tagName === "BUTTON" ? btn.textContent : btn.value) : "";

    var msg = document.createElement("p");
    msg.style.cssText = "text-align:center;margin-top:12px;font-weight:bold;display:none;";
    form.appendChild(msg);

    function setButton(text, disabled) {
      if (!btn) return;
      btn.disabled = disabled;
      if (btn.tagName === "BUTTON") btn.textContent = text; else btn.value = text;
    }

    function showMessage(text, color) {
      msg.textContent = text;
      msg.style.color = color;
      msg.style.display = "block";
      setTimeout(function () { msg.style.display = "none"; }, 5000);
    }

    form.addEventListener("submit", function (e) {
      e.preventDefault();          // page change band
      e.stopPropagation();

      if (phone && phone.value.trim()) {
        var digits = phone.value.replace(/[\s\-+]/g, "");
        if (!/^(91)?[6-9]\d{9}$/.test(digits)) {
          alert("Please enter a valid 10-digit mobile number.");
          phone.focus();
          return;
        }
      }

      setButton("Sending...", true);

      fetch(form.action, {
        method: "POST",
        mode: "no-cors",
        body: new URLSearchParams(new FormData(form))
      })
        .then(function () {
          form.reset();            // form khali
          showMessage("Thank you! Your message has been sent.", "#28a745");
        })
        .catch(function () {
          showMessage("Could not send. Please try again.", "#c0392b");
        })
        .finally(function () {
          setButton(label, false);
        });
    });
  });
}
/* 8. Donate page: copy UPI ID + "Pay with UPI app" button on phones */
function initDonate() {
  var upiEl = Array.prototype.find.call(document.querySelectorAll("h3"), function (h) {
    return /UPI ID/i.test(h.textContent);
  });
  if (!upiEl) return;
  var match = upiEl.textContent.match(/[\w.\-]+@\w+/);
  if (!match) return;
  var upiId = match[0];

  var wrap = document.createElement("div");
  wrap.style.cssText = "text-align:center;margin:10px 0 20px";
  var style = "width:auto;padding:10px 18px;margin:5px;border:none;border-radius:6px;cursor:pointer;" +
              "font-size:1rem;text-decoration:none;display:inline-block;background:#0a7d3b;color:#fff";

  var copyBtn = document.createElement("button");
  copyBtn.type = "button";
  copyBtn.textContent = "Copy UPI ID";
  copyBtn.style.cssText = style;
  copyBtn.addEventListener("click", function () {
    function done() {
      copyBtn.textContent = "Copied ✓";
      setTimeout(function () { copyBtn.textContent = "Copy UPI ID"; }, 2000);
    }
    if (navigator.clipboard && navigator.clipboard.writeText) {
      navigator.clipboard.writeText(upiId).then(done, fallback);
    } else { fallback(); }
    function fallback() {
      var t = document.createElement("textarea");
      t.value = upiId;
      document.body.appendChild(t);
      t.select();
      document.execCommand("copy");
      t.remove();
      done();
    }
  });
  wrap.appendChild(copyBtn);

  if (/Android|iPhone|iPad/i.test(navigator.userAgent)) {
    var pay = document.createElement("a");
    pay.href = "upi://pay?pa=" + encodeURIComponent(upiId) +
               "&pn=" + encodeURIComponent("Shri Siksha Udgami Foundation") + "&cu=INR";
    pay.textContent = "Pay with UPI app";
    pay.style.cssText = style + ";background:#1a56db";
    wrap.appendChild(pay);
  }
  upiEl.parentNode.insertBefore(wrap, upiEl.nextSibling);
}
