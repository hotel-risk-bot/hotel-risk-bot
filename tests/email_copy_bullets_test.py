"""Copy Email carries real bullets into Outlook (Stefan, Dec 22 2026: "my font copy should carry
real bullets if possible", with his Outlook settings: Default Font Aptos, Default Size 12 pt).

Run from the repo root:  python3 tests/email_copy_bullets_test.py

The email body box stays plain text. Copying it (the Copy Email button, or selecting text in the
box and pressing Cmd+C / Ctrl+C) puts two versions on the clipboard: the plain text, as before,
and formatted text with a real bulleted list in Aptos 12 pt. The page's own emailHtml() is run
here with Node when Node is installed; without it only the page checks run.
"""
import json
import os
import re
import shutil
import subprocess
import sys

ROOT = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
PASS = 0


def check(cond, msg):
    global PASS
    if not cond:
        raise AssertionError(msg)
    PASS += 1


page = open(os.path.join(ROOT, "templates", "proposal_web.html"), encoding="utf-8").read()
script = re.findall(r"<script(?![^>]*src)[^>]*>(.*?)</script>", page, re.S)[0]

# ── the page ─────────────────────────────────────────────────────────────────────────────────
check("const EMAIL_COPY_FONT = 'Aptos, " in script and "const EMAIL_COPY_SIZE = '12pt';" in script, "his Outlook font and size")
copy_fn = re.search(r"async function copyEmail\(\) \{.*?\n\}\n", script, re.S).group(0)
check("'text/html': new Blob([emailHtml(body)]" in copy_fn and "'text/plain': new Blob([body]" in copy_fn,
      "the button puts formatted text and plain text on the clipboard")
check("document.execCommand('copy')" in copy_fn and "Press Cmd+C to copy" in copy_fn, "a browser without the formatted clipboard still copies")
check("navigator.clipboard.writeText(body)" not in script, "the plain-only copy is gone")
event_fn = re.search(r"function emailCopyEvent\(e\) \{.*?\n\}\n", script, re.S).group(0)
check("setData('text/plain', picked)" in event_fn and "setData('text/html', emailHtml(picked))" in event_fn and "e.preventDefault()" in event_fn,
      "selecting text in the box and copying carries the same two versions")
check("ta.id !== 'email-body'" in event_fn and "ta.selectionStart === ta.selectionEnd" in event_fn,
      "only the email body box, and only when something is selected")
check("box.addEventListener('copy', emailCopyEvent)" in script, "the box listens for copy")
check('<textarea id="email-body"' in page, "the body box is still a plain text box")
check("Copy Email pastes into Outlook with real bullets, in Aptos 12 pt." in page, "the panel says what the button does")

# ── the formatted text ───────────────────────────────────────────────────────────────────────
node = shutil.which("node")
if node:
    fn = re.search(r"const EMAIL_COPY_FONT.*?\nfunction emailHtml\(text\) \{.*?\n\}\n", script, re.S).group(0)

    def email_html(text):
        out = subprocess.run([node, "-e", fn + "\nprocess.stdout.write(emailHtml(" + json.dumps(text) + "));"],
                             capture_output=True, text=True, timeout=60)
        if out.returncode != 0:
            raise AssertionError(out.stderr)
        return out.stdout

    FONT = "font-family:Aptos, Aptos_EmbeddedFont, Aptos_MSFontService, Calibri, Helvetica, sans-serif;font-size:12pt;"
    P = f'<div style="margin:0;{FONT}">'
    E, B = "</div>", f'<div style="margin:0;{FONT}"><br></div>'
    UL = f'<ul type="disc" style="margin-top:0;margin-bottom:0;{FONT}">'
    LI = f'<li style="margin:0;{FONT}">'
    body = ("Hi Sam,\n\nAttached, is the finalized proposal for Hampton Inn.\n\nThe key points are:\n"
            "- General Liability has a $5,000 deductible & a <25k> contractor deductible.\n"
            "- Umbrella/Excess excludes Assault & Battery.\n\nLet me know if you have any questions.\n\nStefan")
    got = email_html(body)
    want = (f"{P}Hi Sam,{E}{B}{P}Attached, is the finalized proposal for Hampton Inn.{E}{B}"
            f"{P}The key points are:{E}{UL}"
            f"{LI}General Liability has a $5,000 deductible &amp; a &lt;25k&gt; contractor deductible.</li>"
            f"{LI}Umbrella/Excess excludes Assault &amp; Battery.</li></ul>"
            f"{B}{P}Let me know if you have any questions.{E}{B}{P}Stefan{E}")
    check(got == want, "the house style email as formatted text:\n" + got)
    check(got.count("<ul") == 1 and got.count("<li") == 2 and "- " not in re.sub(r"<[^>]+>", "", got), "one real list, no hyphen bullets left")
    check(got.count("<br>") == body.count("\n\n") and "<p" not in got, "a blank line is one empty line; no paragraph tags, which bring their own spacing")
    # two lists, a list at the very start and end, other bullet characters, Windows line ends
    two = email_html("- a\r\n- b\r\n\r\nNext:\r\n\u2022 c\r\n* d")
    check(two == f"{UL}{LI}a</li>{LI}b</li></ul>{B}{P}Next:{E}{UL}{LI}c</li>{LI}d</li></ul>", two)
    check(email_html("-$2,750 is the credit.") == f"{P}-$2,750 is the credit.{E}", "a negative amount is not a bullet")
    check(email_html("Umbrella - excess of $1M") == f"{P}Umbrella - excess of $1M{E}", "a hyphen inside a line is not a bullet")
    check(email_html("") == B and email_html("Stefan") == f"{P}Stefan{E}", "empty and one line")
    check("<script" not in email_html("- <script>alert(1)</script>"), "text is escaped")
else:
    print("email_copy_bullets_test: Node is not installed, formatted-text checks skipped")

print(f"email_copy_bullets_test: {PASS} checks passed")
