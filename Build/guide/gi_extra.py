"""Concept animations, glossary and reading routes for the interactive guide.

The animations are plain HTML boxes moved by CSS classes. Each has beats; beat k adds class b<k> to the stage
(and at<k> for that beat alone). The markup ships in its final state, which is the static frame used in print
and when motion is reduced. The caption list under each animation is its full text equivalent.
"""

GLOSS = {
    "file": "One client matter. It has a file number, the same number Intapp uses.",
    "workbook": "The Excel file. One workbook covers one fiscal year.",
    "hard date": "A date that cannot slip: a court date, a hearing, a filing or service deadline, a closing or contract deadline, an undertaking, or a to-do you marked hard. Hard dates fill the Key dates list on Today and the Key Dates page.",
    "filing or service deadline": "A kind of task: a date by which something must be filed or served. It is a hard date, marked (!), and comes with one to-do to prepare it.",
    "Key Dates page": "A front page with six count tiles and every open hard date on every file: dates you cannot move. Its link on every page shows how many are overdue or due in the next 7 days.",
    "Growth page": "A front page with your review, wins and feedback, training, pro bono and activities.",
    "paging arrows": "The small pair of arrows at the right edge of a list, beside its first rows. Down shows the next page, up the one before. After the last page the list starts again.",
    "tile": "A box that shows one count. The Key Dates page has six. Coming up on Today has three, and the arrows beside them pick which one the list shows.",
    "Outbox": "A sheet in last year's workbook, for the paste route only. It holds the rows to carry forward as plain values, so an ordinary paste works.",
    "Landing": "A sheet in the new workbook. It lines the pasted rows up with this version's columns, matched by name.",
    "SettingsIn": "A sheet in the new workbook. The settings that came in the block land here, lined up with the Settings sheet, ready to copy.",
    "Import": "A sheet in the new workbook. Last year's rows arrive here: Copilot writes them, or you paste them at the yellow cell.",
    "attach": "A word you type in the new workbook when an import stopped part way. Copilot reads last year's workbook again and finishes the import.",
    "Export": "A sheet of formulas that lists every row that travels. Copilot reads it when you import. You do not copy from it.",
    "Python script": "A short script that never changes. Copilot runs it to read last year's workbook. You run nothing yourself.",
    "RolloverKind": "A setting with two values. Year end: time entries stay behind and a new year starts. Version move: everything travels, mid-year.",
    "text update": "New wording for the rules, the cards and the start line, pasted once at the yellow cell of the Updates sheet. It is used whole, or not at all.",
    "house notes": "Five lines on Settings for your standing preferences. Copilot reads them when you paste the start line. They never override a rule.",
    "start line": "The first message of every Copilot session. You copy it from the Today page. Copilot answers Ready and the date.",
    "apply": "Your reply that writes a plan. A plain yes (yes, yes, do it, go ahead) does the same. Neither writes items marked (!). Any other reply, looks fine included, writes nothing.",
    "confirm": "Your reply that writes everything, including items marked (!).",
    "(!)": "The mark on a court date, hearing, filing or service deadline, closing or contract deadline, undertaking or voided time entry. These need confirm, not apply.",
    "TimeCheck": "A sheet with one row for each calendar day: Intapp's total beside the workbook's total, and MATCH or DIFF.",
    "FileKey": "A file number with leading zeros removed. It is how an Intapp client and matter number finds its file.",
    "Intapp": "The time system used as the example in this guide. Read it as your firm's time system: any equivalent works the same way.",
    "brief": "A word you type when Copilot in Excel cannot reach your mail. It writes one prompt for the main Copilot app, which returns a Word document you attach back.",
}

# (id, label, blurb, [(step text, hash)])
ROUTES = [
    ("new", "I am new", "From nothing to a normal day.", [
        ("Read the method in six lines", "start"),
        ("Tick through the set up checklist", "setup"),
        ("Walk through set up, step by step", "setup:setup:1"),
        ("Practise your first session", "practice:first"),
        ("Practise set up from nothing", "practice:setup"),
        ("Walk through a day", "day:day:1"),
        ("Practise morning", "practice:morning"),
        ("Practise saying what happened", "practice:note"),
        ("Practise the replies that write", "practice:approve"),
        ("Practise a filing deadline", "practice:deadline"),
        ("Practise the Key Dates page", "practice:deadlines"),
        ("Walk through time", "time:time:1"),
        ("Practise time from an Intapp report", "practice:time"),
        ("Learn to read the pages", "pages:pages:1"),
        ("Practise lists, arrows and tiles", "practice:paging"),
        ("Know where Fix it is", "fix"),
    ]),
    ("yearend", "Year end", "Move open work and settings into a fresh workbook.", [
        ("See what travels and what stays", "year"),
        ("Walk through the year end", "year:rollover-old:1"),
        ("Type import year end and read the report", "year:rollover-new:2"),
        ("Practise the whole year end", "practice:yearend"),
        ("If import does not work: the paste route", "year:rollover-paste:1"),
        ("Keep the Import sheet messages handy", "fix"),
    ]),
    ("vmove", "A newer version, mid-year", "A version move: everything travels, time entries too.", [
        ("Compare a year end with a version move", "older"),
        ("Walk through a version move", "older:vmove:1"),
        ("Practise a version move", "practice:vmove"),
    ]),
]


def routes_html():
    btns = "".join(f'<button class="pathb" data-path="{i}"><b>{l}</b><span>{b}</span></button>' for i, l, b, _ in ROUTES)
    btns += '<button class="pathb" data-path="browse"><b>Just browsing</b><span>No route. Use the menu.</span></button>'
    lists = ""
    for i, l, b, steps in ROUTES:
        items = "".join(f'<li><label><input type="checkbox" data-rt="{i}:{k}" data-h="{h}"><a href="#{h}">{t}</a></label></li>' for k, (t, h) in enumerate(steps))
        lists += (f'<div class="route" data-route="{i}"><div class="route-head"><b>Your route: {l}</b><span class="route-n screen-only"></span>'
                  f'<span class="meter screen-only"><i></i></span></div><ol>{items}</ol></div>')
    return (f'<div class="paths"><h2 style="margin-top:14px">Where do you want to start?</h2><div class="pathrow screen-only">{btns}</div>{lists}'
            f'<p class="cap screen-only">Choosing a route only adds this list. The whole guide stays in the menu. Steps tick themselves when you open them.</p></div>')


def gloss_html():
    rows = "".join(f'<tr id="gl-{k.replace(" ", "-").replace("(!)", "bang")}"><td><b>{k}</b></td><td>{v}</td></tr>' for k, v in GLOSS.items())
    return f'<h2 id="glossary">Words used in this guide</h2><table class="t gloss">{rows}</table>'


def _anim(aid, title, body, caps, label="Animation drawn for this guide. It shows the idea, not a real screen."):
    n = len(caps)
    cls = " ".join(f"b{k}" for k in range(1, n + 1)) + f" at{n}"
    lis = "".join(f"<li>{c}</li>" for c in caps)
    return (f'<div class="anim" id="anim-{aid}" data-n="{n}"><div class="anim-head"><b>{title}</b><span class="draw-badge">Animation</span></div>'
            f'<div class="anim-scroll"><div class="anim-stage {cls}">{body}</div></div>'
            f'<div class="anim-ctl screen-only"><button class="a-play">Play</button><button class="a-pause" hidden>Pause</button><button class="a-replay">Replay</button>'
            f'<button class="a-prev" aria-label="Previous beat">&#8592;</button><span class="a-n"></span><button class="a-next" aria-label="Next beat">&#8594;</button>'
            f'<span class="a-note">{label}</span></div><ol class="anim-cap">{lis}</ol></div>')


def box(x, y, w, h, cls="", text="", extra=""):
    return f'<div class="ab {cls}" style="left:{x}px;top:{y}px;width:{w}px;height:{h}px" {extra}>{text}</div>'


def anim_flow():
    b = box(10, 8, 150, 26, "chip you s1", "You: morning")
    for i, t in enumerate(["Your mail", "Your calendar", "Your documents"]):
        y = 60 + i * 52
        b += box(10, y, 150, 34, "src", t) + box(150, y + 11, 12, 12, f"pk pk{i}")
    b += box(250, 40, 190, 180, "cop", "<b>Copilot, inside Excel</b>")
    for i, t in enumerate(["1. Tasks: FocusDate today", "2. Tasks: FocusDate today", "3. Notes: one row"]):
        b += box(262, 78 + i * 30, 166, 24, "pl s3", t)
    b += box(262, 172, 166, 20, "lab s3 h4", "Plan. Nothing written yet.")
    b += box(290, 228, 110, 26, "chip you s4", "You: apply")
    b += box(500, 40, 190, 180, "tbl", "<b>Your workbook</b>")
    for i in range(4):
        b += box(512, 78 + i * 30, 166, 24, "rw" + (" s5g" if i else " old"), "existing row" if not i else "")
    b += box(512, 198, 166, 18, "lab s5", "Written after apply")
    b += '<div class="ab arrow s2" style="left:170px;top:120px;width:70px">reads</div><div class="ab arrow s5" style="left:446px;top:120px;width:50px">writes</div>'
    return _anim("flow", "How one request becomes rows", b, [
        "You type a word, or say what happened.",
        "Copilot reads your mail, calendar and documents itself. You stay in Excel.",
        "It shows a numbered plan. Nothing is written yet.",
        "You reply apply.",
        "Only now do the rows land in the workbook."])


def anim_time():
    b = box(10, 8, 250, 236, "card", "<b>Intapp report</b>")
    b += box(440, 8, 250, 150, "card", "<b>TimeLog</b>")
    ent = [("Nov 5", "2.4"), ("Nov 5", "1.6"), ("Nov 5", "1.0"), ("Nov 6", "3.2"), ("Nov 6", "0.8"), ("Nov 6", "0.5")]
    for i, (d, h) in enumerate(ent):
        y = 38 + i * 19 + (8 if i > 2 else 0)
        b += box(452, y, 226, 16, "slot")
        b += box(22, y, 226, 16, "ent ghost", f"{d} &nbsp; {h} h")
        b += box(22, y, 226, 16, f"ent fly {'late' if i == 5 else 'go'}", f"{d} &nbsp; {h} h")
    b += box(22, 176, 226, 16, "lab", "Subtotal Nov 5: 5.0 &nbsp; Nov 6: 4.5")
    b += box(22, 200, 226, 30, "chip you s1", "Attach it, then type: time")
    b += box(440, 166, 250, 78, "card", "<b>Time check</b>")
    b += box(452, 192, 226, 18, "chk s3", "Nov 5 &nbsp; Intapp 5.0 &nbsp; workbook 5.0 &nbsp; <b class='ok'>MATCH</b>")
    b += box(452, 216, 226, 18, "chk s4 h6", "Nov 6 &nbsp; Intapp 4.5 &nbsp; workbook 3.7 &nbsp; <b class='bad'>DIFF</b>")
    b += box(452, 216, 226, 18, "chk s6", "Nov 6 &nbsp; Intapp 4.5 &nbsp; workbook 4.5 &nbsp; <b class='ok'>MATCH</b>")
    b += '<div class="ab arrow s2" style="left:275px;top:84px;width:150px">one row per entry</div>'
    b += '<div class="ab arrow s5 h6" style="left:275px;top:140px;width:150px">time again for Nov 6</div>'
    return _anim("time", "Time: entries in, each day checked", b, [
        "You attach an Intapp report and type time.",
        "Copilot lists every row, and after apply each entry becomes one TimeLog row, copied exactly. Here one entry for Nov 6 was missed.",
        "Time check, Nov 5: Intapp's subtotal equals the workbook's total. MATCH.",
        "Nov 6: Intapp says 4.5, the workbook holds 3.7. DIFF.",
        "You type time again for that day. A report replaces the day's rows, so nothing is doubled, and the missing entry lands.",
        "Nov 6 now reads MATCH."])


def anim_cap():
    b = box(10, 8, 680, 24, "lab big", "Pro bono hours through the fiscal year")
    b += box(20, 70, 660, 40, "meter")
    b += box(20, 70, 0, 40, "fillc")
    b += box(570, 70, 0, 40, "over")
    b += box(569, 54, 2, 72, "capline") + box(520, 34, 100, 18, "lab", "Cap: 150 hours")
    for i, m in enumerate(["Jan", "Mar", "May", "Jul", "Sep", "Nov"]):
        b += box(20 + i * 110, 114, 60, 16, "lab left", m)
    for k, (rec, cnt) in enumerate([(60, 60), (120, 120), (150, 150), (180, 150)], start=1):
        hide = f" h{k + 1}" if k < 4 else ""
        b += box(20, 146, 660, 26, f"count s{k}{hide}", f"Recorded: <b>{rec}</b> hours &nbsp;&nbsp; Counts toward target: <b>{cnt}</b> hours")
    b += box(400, 186, 280, 22, "lab s4", "Hours past the cap are still recorded. They stop counting.")
    b += box(20, 200, 300, 44, "card set s5", "<b>Settings</b> &nbsp; Pro bono, YearlyCap: <b>150</b><br>Change it by telling Copilot.")
    return _anim("cap", "The pro bono cap", b, [
        "By April you have recorded 60 pro bono hours. All 60 count toward your target.",
        "By August, 120 hours. All count.",
        "In October you reach 150 hours: the yearly cap.",
        "Later hours are still recorded, but only 150 count toward target.",
        "The cap is one number on Settings. It is 150 unless you change it."])


def anim_ladder():
    rungs = [("1. Broad", "Workbook, mail, calendar, Teams, OneDrive, SharePoint"), ("2. Directed", "The folders on Settings, one file at a time"),
             ("3. What you attach", "A screenshot, a document, a report"), ("4. brief", "A prompt for the main Copilot app"), ("5. Ask you", "One short list of questions")]
    b = ""
    for i, (t, d) in enumerate(rungs):
        b += box(10, 8 + i * 48, 400, 40, f"rung r{i + 1}", f"<b>{t}</b><span>{d}</span>")
    b += box(330, 16, 72, 22, "mark bad s2", "nothing") + box(330, 64, 72, 22, "mark ok s4", "found")
    b += box(440, 8, 250, 96, "card set s5", "<b>Settings</b><br>ReachMail: <b>Directed</b><br>Next time Copilot starts at that rung.")
    b += box(440, 120, 250, 112, "card s6", "<b>If a rung fails, the next takes over.</b><br>Each reply ends with what was read and what was not reached.")
    return _anim("ladder", "How Copilot looks for context", b, [
        "Copilot tries the widest search first: the workbook, your mail and calendar, Teams and your documents.",
        "Here the broad mail search returns nothing.",
        "So it narrows: the mail folders and document places you named on Settings, one file and one date range at a time.",
        "The directed search finds the email.",
        "Settings records which rung worked, so next time Copilot starts there.",
        "If that fails too: anything you attach, then the word brief, then it asks you. It never guesses."])


def anim_roll():
    b = box(10, 8, 200, 236, "card wbk", "<b>Last year's workbook</b>")
    b += box(225, 8, 190, 150, "card tray", "<b>Copilot</b><span>reads with a fixed script</span>")
    b += box(440, 8, 250, 236, "card wbk", "<b>This year's workbook</b><span>Import, then your tables</span>")
    trav = ["Open files, tasks, hard dates", "Notes, contacts, documents", "Activities and career", "Settings, lists, holidays"]
    stay = ["Time entries", "Closed files", "Finished tasks", "The change log"]
    for i, t in enumerate(trav):
        b += box(20, 36 + i * 24, 180, 20, "it ghost", t) + box(20, 36 + i * 24, 180, 20, "it tv", t)
    for i, t in enumerate(stay):
        b += box(20, 142 + i * 24, 180, 20, "it st", t)
    b += box(225, 166, 190, 78, "lab left s5", "Stays behind at a year end: time entries, closed files, finished tasks, the change log. Nothing is deleted.")
    b += box(60, 100, 100, 30, "stamp s6", "Closed")
    b += box(452, 196, 226, 36, "lab s4", "Filed in your tables. Every row matches.")
    return _anim("roll", "Year end: what moves, what stays", b, [
        "At year end, last year's workbook holds everything.",
        "In a fresh workbook you type import year end. Copilot reads the open rows, your settings and your lists from last year's workbook.",
        "It writes them into the Import sheet and compares every cell.",
        "It files every row into its table and your settings into Settings, then reports.",
        "Time entries, closed files, finished tasks and the change log stay behind. Each file's hours to date carry on as one number. In a version move they travel too.",
        "Last year's workbook is set to Closed and renamed. Nothing in it is deleted."])


ANIM_CSS = r"""
.anim{background:#fff;border:1.5px solid var(--navy);border-radius:9px;margin:14px 0;padding:10px 14px;max-width:760px}
.anim-head{display:flex;justify-content:space-between;align-items:center;margin-bottom:6px;color:var(--navy)}
.anim-scroll{overflow-x:auto}
.anim-stage{position:relative;width:700px;height:256px;background:#f6f8fb;border:1px solid var(--line);border-radius:6px;font-size:12.5px;line-height:1.25;margin:0 auto}
.ab{position:absolute;box-sizing:border-box;transition:transform .9s ease,opacity .5s ease,background .5s ease,width .9s ease,border-color .4s,color .4s}
.ab.chip{background:#e8ebee;border-radius:12px;padding:4px 10px;font-weight:600;white-space:nowrap;overflow:hidden}
.ab.src{background:#fff;border:1.5px solid var(--navy);border-radius:6px;padding:8px 10px;font-weight:600;color:var(--navy)}
.ab.pk{background:var(--wine);border-radius:50%;opacity:0}
.ab.cop,.ab.tbl,.ab.card{background:#fff;border:1.5px solid var(--navy);border-radius:8px;padding:6px 10px;color:var(--navy)}
.ab.card span,.ab.rung span{display:block;font-size:11.5px;color:var(--mute);font-weight:400}
.ab.pl{background:#DCE6F0;border-radius:4px;padding:4px 8px;white-space:nowrap;overflow:hidden}
.ab.lab{color:var(--mute);font-size:11.5px;text-align:center}.ab.lab.left{text-align:left}.ab.lab.big{font-size:13.5px;color:var(--navy);font-weight:700;text-align:left}
.ab.rw{border:1px solid #c5ccd6;border-radius:3px;background:#fff;padding:4px 8px;color:var(--mute)}
.ab.arrow{color:var(--navy);font-size:11.5px;text-align:center;border-bottom:2px solid var(--gold);padding-bottom:2px}
.ab.slot{border:1px dashed #9aa7b6;border-radius:3px;background:#fff}
.ab.ent{background:#DCE6F0;border-radius:3px;padding:1px 8px;white-space:nowrap;font-size:11.5px}
.ab.ent.ghost,.ab.it.ghost{opacity:.35}
.ab.chk{font-size:11.5px;white-space:nowrap;background:#fff;padding:1px 4px}
.ab .ok{color:#0b5c30;background:#E3F1E7;padding:0 5px;border-radius:3px}.ab .bad{color:#8B1E3F;background:#F4C7C3;padding:0 5px;border-radius:3px}
.ab.meter{background:#fff;border:1.5px solid var(--navy);border-radius:5px}
.ab.fillc{background:var(--xl);border-radius:4px 0 0 4px}
.ab.over{background:repeating-linear-gradient(45deg,#c9a227,#c9a227 5px,#f3e9c9 5px,#f3e9c9 10px)}
.ab.capline{background:var(--wine)}
.ab.count{background:#fff;border:1px solid var(--line);border-radius:5px;padding:4px 10px;font-size:13.5px}
.ab.set{border-color:var(--gold);background:#FFF7D1;color:#222}
.ab.rung{background:#fff;border:1.5px solid #9aa7b6;border-radius:6px;padding:4px 10px;color:#44505c}
.ab.mark{border-radius:11px;text-align:center;font-weight:700;font-size:11.5px;padding-top:3px}
.ab.mark.bad{background:#F4C7C3;color:#8B1E3F}.ab.mark.ok{background:#E3F1E7;color:#0b5c30}
.ab.it{border-radius:4px;padding:2px 8px;white-space:nowrap;overflow:hidden;font-size:11.5px}
.ab.it.tv,.ab.it.ghost{background:var(--gold);color:#1b2a3d;font-weight:600}
.ab.it.st{background:#e3e6ea;color:#55606b}
.ab.stamp{border:3px solid var(--wine);color:var(--wine);font-weight:800;text-align:center;font-size:16px;transform:rotate(-12deg);background:rgba(255,255,255,.85);padding-top:2px}
.ab.tray{border-style:dashed}
/* states: an element with class s<k> shows from beat k; h<k> hides it again from beat k */
.anim-stage .s1,.anim-stage .s2,.anim-stage .s3,.anim-stage .s4,.anim-stage .s5,.anim-stage .s6{opacity:0}
.anim-stage.b1 .s1,.anim-stage.b2 .s2,.anim-stage.b3 .s3,.anim-stage.b4 .s4,.anim-stage.b5 .s5,.anim-stage.b6 .s6{opacity:1}
.anim-stage.b2 .h2,.anim-stage.b3 .h3,.anim-stage.b4 .h4,.anim-stage.b5 .h5,.anim-stage.b6 .h6{opacity:0}
#anim-flow .at2 .pk{opacity:1;transform:translateX(96px)}
#anim-flow .b5 .s5g{background:var(--gold);border-color:var(--gold)}
#anim-time .b2 .fly.go,#anim-time .b5 .fly.late{transform:translateX(430px);background:var(--navy);color:#fff}
#anim-time .at1 .card:first-child{box-shadow:0 0 0 3px var(--gold)}
#anim-cap .b1 .fillc{width:220px!important}#anim-cap .b2 .fillc{width:440px!important}#anim-cap .b3 .fillc{width:550px!important}
#anim-cap .b4 .over{width:110px!important}
#anim-ladder .at1 .r1,#anim-ladder .at3 .r2{border-color:var(--gold);box-shadow:0 0 0 3px rgba(201,162,39,.45);color:#111}
#anim-ladder .b2 .r1{border-color:#8B1E3F;background:#FBEAEA}
#anim-ladder .b4 .r2{border-color:var(--xl);background:#EEF7F1;color:#111}
#anim-ladder .at6 .r3,#anim-ladder .at6 .r4,#anim-ladder .at6 .r5{border-color:var(--gold)}
#anim-roll .b2 .tv{transform:translateX(210px)}
#anim-roll .b3 .tv{transform:translateX(442px)}
#anim-roll .b4 .tv{transform:translate(442px,56px);background:var(--xl);color:#fff}
#anim-roll .b5 .st{box-shadow:0 0 0 2px var(--wine)}
.anim-ctl{display:flex;gap:8px;align-items:center;margin:8px 0 2px;flex-wrap:wrap}
.anim-ctl button{border:1px solid #9aa7b6;background:#fff;border-radius:6px;padding:3px 12px;font-size:13.5px;font-weight:600;color:var(--navy)}
.anim-ctl button.a-play{background:var(--navy);color:#fff;border-color:var(--navy)}
.anim-ctl button[hidden]{display:none}
.anim-ctl .a-n{font-size:12.5px;color:var(--mute);min-width:44px;text-align:center}
.anim-ctl .a-note{font-size:12px;color:var(--mute);margin-left:auto}
.anim-cap{margin:6px 0 0 22px;padding:0;font-size:14px}
.anim-cap li{padding:1px 4px;border-radius:4px;color:#44505c}
.anim-cap li.on{background:#FFF4C2;color:#111;font-weight:600}
"""
