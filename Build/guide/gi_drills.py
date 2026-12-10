"""Practice drills for the interactive guide. Every file, person and entry here is fictional SAMPLE data.

Each step: t = click | type | key | send | menu | info. `after` lists what the simulated workbook and Copilot do
once the learner makes the right move. Rectangles are resolved by the Assets object for whichever picture
(real capture or rendered page) the build chose for that view.
"""

DOC = '<span class="doc">Documented</span>'
INF = '<span class="inf">Inferred</span>'
BANG = '<span class="bang">(!)</span>'


def src(read, missed="none"):
    return f'<span class="src">Sources read: {read}; not reached: {missed}.</span>'


def say(w):
    return f'<span class="say">{w}</span>'


def kbd(*k):
    return "+".join(f"<kbd>{x}</kbd>" for x in k)


# Where things are on a rendered page, by the words printed there (exact, unlike estimated cell geometry).
def span(t1, t2=None, x=(0.3, 99.7), pad=0.3):
    return ("span", t1, t2 or t1, x[0], x[1], pad)


def until(t1, t2=None, x=(0.3, 99.7), gap=1.0):   # gap: clear space above t2, in line heights of t1
    return ("until", t1, t2, x[0], x[1], gap)


def tile(label, width, lines=3.2):                # a count tile: its label and the figure under it; width in percent of the picture
    return ("tile", label, width, lines)


T_NUM = span("Your numbers", "Time loaded", (0.5, 66))
T_HEALTH = until("Workbook health", "Talk to Copilot", (66.3, 99.6), gap=2.2)
T_TOP = span("Your numbers", "Time loaded")
T_WORDS = until("Talk to Copilot", "Start line", gap=0.3)
T_START = until("Start line", "Rules and cards", gap=0.15)
T_FIVE_TOP = until("=Today's five", None)
T_FIVE = until("=Today's five", "Key dates: court dates")
T_HARD = until("Key dates: court dates", "=Overdue and this week")
T_NOW_TOP = until("=Overdue and this week", None)
T_NOW = until("=Overdue and this week", "=Coming up")
T_COMING = until("=Coming up", "=No due date")
T_TILES = span("Next week", None, (0.5, 76), 0.7)
T_NODUE = until("=No due date", "Also waiting")
T_WAIT = span("Also waiting", pad=0.5)
SPIN1, SPIN2, SPINT = ("text", "=#spin1"), ("text", "=#spin2"), ("text", "=#spintile")
DOWN1, UP1, DOWNT = ("text", "=#spin1down"), ("text", "=#spin1up"), ("text", "=#spintiledown")
D_TILES = until("At a glance", "=All hard dates", gap=1.0)
D_ALL = until("=All hard dates", None)
UYELLOW = ("under", "=Name, pasted", 13)   # the yellow cell on the Updates sheet: the cell under this heading
YELLOW = ("pct", (0.7, 29, 15, 38.6))     # the yellow paste cell on the rendered Import sheet (measured from the picture)
BAR = span("Your next step", pad=1.0)
TABLE = span("=Files", "=Settings and lists", pad=0.25)
NEWSTEPS = span("1. Bring in the block", "3. Check it arrived", pad=1.1)
MANIFEST = span("What will travel", "Never travels", pad=0.4)
ARRIVAL = until("Arrival, band by band", None, (0.3, 99.7), gap=0)   # the heading on the Import sheet


def STEP(t):
    return span(t, pad=1.1)


# What Copilot says after an import of the sample workbooks. The lists in brackets are what the import script prints for them.
OK_YE = "['PMOS-EXPORT', '4.0', '26', 46387.0, 260, 0, 'Year end'] 260 1754"
OK_VM = "['PMOS-EXPORT', '4.0', '26', 46339.0, 269, 0, 'Version move'] 269 1848"
ROWS_YE = "260"
NOTES = ("<br>House notes, for you to read: 1. Narratives: start with an action verb. 2. Replies: short lists, no tables.")
REPORT_YE = ("<b>Imported.</b> Every line reads 0 cells differing. Data issues 0. Import &gt; Status: <b>Imported on 2027-01-04</b>.<br>"
             "From PMOS FY26.xlsx: FY26, dated 2026-12-31, " + ROWS_YE + " rows sent.<br>"
             "Rows: Files 3, Tasks 11, Notes 4, Contacts 4, Documents 3, Activities 6, Career 3. Your settings and lists came too.<br>"
             "Not carried: 0. Links emptied: 0. Values added to lists: none." + NOTES)
REPORT_VM = ("<b>Imported.</b> Every line reads 0 cells differing. Data issues 0. Import &gt; Status: <b>Imported on 2026-11-13</b>.<br>"
             "From PMOS 4.0 FY26.xlsx: FY26, dated 2026-11-13, 269 rows sent.<br>"
             "Rows: Files 3, Tasks 11, Notes 4, Contacts 4, Documents 3, Activities 6, Career 3, TimeLog 9. Your settings and lists came too.<br>"
             "Not carried: 0. Links emptied: 0. Values added to lists: none." + NOTES)

YES = ["yes", "yes, do it", "yes do it", "go ahead"]          # a plain yes to the one waiting proposal writes it, as apply does
APPLY_HINTS = [[r"^(ok|okay|sure|go|do it|looks (fine|good)|fine|good|y|sounds good)$", "That is not one of the replies that write: Copilot would ask what to change. Type <span class=\"say\">apply</span>, or a plain <span class=\"say\">yes</span>."],
               [r"^no$", "<b>no</b> would stop here and write nothing. For this drill, type <span class=\"say\">apply</span>."],
               [r"^undo$", "Nothing has been written yet, so there is nothing to undo. Type <span class=\"say\">apply</span>."]]
CONFIRM_HINTS = [[r"^apply", "This plan is marked (!). <b>apply</b> leaves (!) items waiting. Type <span class=\"say\">confirm</span>."],
                 [r"^(yes|yes,? do it|go ahead|ok|okay|sure|go|do it|y)$", "A plain yes writes ordinary items only. (!) items need the word itself: type <span class=\"say\">confirm</span>."],
                 [r"^no$", "<b>no</b> would stop here. For this drill, type <span class=\"say\">confirm</span>."]]


def T(coach, show, after, accept=None, kw=None, hints=None, wrong=None):
    d = dict(t="type", coach=coach, show=show, after=after)
    if kw:
        d["kw"] = kw
    else:
        d["accept"] = accept or [show]
    if hints:
        d["hints"] = hints
    if wrong:
        d["wrong"] = wrong
    return d


def C(coach, target, after=None, miss=None, dlg=None, wrong=None):
    d = dict(t="click", coach=coach, target=target, after=after or {})
    if miss:
        d["miss"] = miss
    if dlg:
        d["dlg"] = dlg
    if wrong:
        d["wrong"] = wrong
    return d


def KEY(coach, keys, after=None, khints=None):
    d = dict(t="key", coach=coach, keys=keys, after=after or {})
    if khints:
        d["khints"] = khints
    return d


def I(coach, after=None):
    return dict(t="info", coach=coach, after=after or {})


def drills(A, K):
    import updates as U
    R = A.rect                      # R(view, rng, at=None) -> [x0, y0, x1, y1]
    ui = lambda n: {"ui": n}
    r = lambda *a, **k: {"r": R(*a, **k)}
    OLD, NEW = "PMOS FY26.xlsx", "PMOS FY27.xlsx"
    ready = lambda d: [["you long", K.START], ["cop", f"<b>Ready.</b> {d}."]]
    out = {}

    # ------------------------------------------------------------------ 1 first session
    out["first"] = dict(
        no=1, title="Your first session", time="2 minutes", blurb="Open Copilot, copy the start line, paste it, read Ready.",
        book="old", books=[["old", OLD]], view="today", pane=False,
        steps=[
            C("The workbook is open from OneDrive and AutoSave is on. Now open Copilot: click <b>Copilot</b>, top right. In Excel it is on the ribbon.",
              ui("copilot"), dict(pane=True, reply=["Hi. Ask me about this workbook, or tell me what to change."]),
              miss="That is the sheet. The <b>Copilot</b> button is at the top right, above the sheet."),
            C("Choose <b>Agent mode</b> if it is offered. Click it, under the message box.", ui("agent"), dict(agent=True),
              miss="Look under the Copilot message box, bottom right: <b>Agent mode</b>."),
            C("Now the start line. On the Today page, click the box under <b>Start line</b>.",
              r("today", "B18:M19", T_START), dict(sel=R("today", "B19:M19", until(K.TAG + " start", "Rules and cards", gap=0.15)), cell="B19", fx=K.START),
              miss="Not that box. The start line is the paragraph that begins <b>PMOS " + K.VERSION + " start</b>."),
            KEY(f"The box is selected. Copy it: press {kbd('Ctrl', 'C')}.", "ctrl+c", dict(ants=True, stat="Select destination and press ENTER or choose Paste"),
                khints={"ctrl+v": "Copy first. Press <kbd>Ctrl</kbd>+<kbd>C</kbd>."}),
            C("Click in the Copilot message box.", ui("box"), dict(focus=True),
              miss="Click the box that says <b>Message Copilot</b>, at the bottom of the Copilot pane."),
            KEY(f"Paste: press {kbd('Ctrl', 'V')}.", "ctrl+v", dict(box=K.START),
                khints={"ctrl+c": "You copied already. Now paste: <kbd>Ctrl</kbd>+<kbd>V</kbd>."}),
            dict(t="send", coach=f"The start line is in the box. Send it: press {kbd('Enter')}, or click the arrow.",
                 after=dict(user=K.START, reply=["<b>Ready.</b> 2026-11-13."], sel=None)),
            I("Copilot answers <b>Ready</b> and the workbook's date, and nothing else. That is how you know the rules are loaded, and your house notes on Settings with them. "
              "From here you type a word, say what happened, or ask a question."),
        ],
        learned=["Copilot lives on the Excel ribbon. The separate Copilot app cannot see the workbook.",
                 "The start line is the first message of every session. You copy it; you never type it.",
                 "Ready and a date means the rules and your house notes are loaded."],
        real=["It may add a short sentence after Ready. That is fine.",
              "If Writes blocked or Data issues is above 0, it lists them. Fix those first.",
              "If it refuses the start line, start a new chat in the pane and paste again.",
              "Agent mode may not be offered in your Copilot. The drill works the same without it."])

    # ------------------------------------------------------------------ 2 morning
    out["morning"] = dict(
        no=2, title="Morning", time="1 minute", blurb="One word. Copilot reads your mail and proposes today's five.",
        book="old", books=[["old", OLD]], view="today", seed={"old": ready("2026-11-13")},
        steps=[
            T("Copilot is Ready. Start the day: type <span class=\"say\">morning</span> and press Enter.", "morning", dict(reply=[
                "<b>Numbers</b> (quoted from the Numbers sheet)<br>Hours counted to target MTD: 7.6 of 140<br>Ahead (+) / behind (-) pace: -55.4<br>Weekly pace: -20.4<br>Data issues: 0",
                "<b>Needs attention</b><ul><li>T26-0007 File reply to counterclaim, Mon Nov 23: Due soon, NOT DOCKETED</li><li>T26-0003 Draft list of documents: Stale wait</li></ul>"
                "<b>New since Nov 12:</b> 14 items read. One asks for something: SAMPLE Partner A, Nov 12, \"Reply draft\": wants the draft reply before the Nov 23 filing date."
                "<br><b>Today's five:</b> one task has today's date so far, T26-0001. <b>Plan</b><ol><li>Tasks T26-0002 Draft reply to counterclaim: FocusDate = 2026-11-13</li>"
                "<li>Tasks T26-0003 Draft list of documents: FocusDate = 2026-11-13</li><li>Tasks T26-0006 Examination of plaintiff's representative: FocusDate = 2026-11-13</li>"
                "<li>Tasks T26-0007 File reply to counterclaim: FocusDate = 2026-11-13</li></ol>"
                "Nothing is written yet. Reply apply, apply 1,4, or no." + src("mail, calendar, Teams")]),
              hints=[[r"good ?morning|hello|hi", "No greeting needed. The word alone runs the routine: <span class=\"say\">morning</span>."]]),
            T("Read the plan. Four tasks would join today's five. Nothing is written yet. Type <span class=\"say\">apply</span>.", "apply",
              dict(view="today-morning", flash=[R("today-morning", "B23:M30", T_FIVE_TOP)], reply=[
                  "<b>Written.</b> T26-0002, T26-0003, T26-0006 and T26-0007. Check blank on all four. Hygiene on T26-0007: NOT DOCKETED. ChangeLog X26-0002."]),
              accept=["apply", "confirm", "apply 1,2,3,4"] + YES, hints=APPLY_HINTS),
            I("Look at <b>Today's five</b>: five lines now. You never typed in a cell. Copilot quoted your numbers from the workbook; it did not work them out."),
        ],
        learned=["One word runs a whole routine.", "Copilot shows a numbered plan first. Nothing changes until you reply apply.",
                 "Today's five holds up to five tasks, picked with morning or evening.",
                 "Every reply that read your mail ends with what it read and what it could not reach."],
        real=["The mail items will be your own, and there may be many more of them.", "It may ask which file an email belongs to. It never guesses a file number.",
              "If it cannot reach mail or calendar, it says so and works from the workbook alone."])

    # ------------------------------------------------------------------ 3 approving a plan: apply, or a plain yes
    out["approve"] = dict(
        no=3, title="Approving a plan: apply or yes", time="1 minute",
        blurb="apply or a plain yes writes the one plan that waits. looks fine does not: Copilot asks what to change.",
        book="old", books=[["old", OLD]], view="tasks", seed={"old": ready("2026-11-13")},
        steps=[
            T("Ask for a small change. For example: <i>update T26-0004 to Next</i>", "update T26-0004 to Next", dict(reply=[
                "<b>Plan</b><ol><li>Tasks T26-0004 Update discovery plan precedent: Status Inbox, then Next</li></ol>Nothing is written yet. Reply apply or yes, or tell me what to change."]),
              kw=[r"t26-0004|0004|precedent", r"next"], wrong="Name the task and the new status. For example: <b>update T26-0004 to Next</b>."),
            T("The plan waits. See what an approving remark does: type <i>looks fine</i>.", "looks fine", dict(reply=[
                "<b>looks fine</b> is not one of the replies that write, so nothing was written. Is there anything to change? To write the plan, reply <b>apply</b> or <b>yes</b>."]),
              accept=["looks fine", "looks good", "fine"],
              hints=[[r"^(apply|yes|yes,? do it|go ahead|confirm)$", "That would write it. First type <i>looks fine</i>, to see that it does not."]]),
            T("Nothing changed. Now approve it in plain words: type <span class=\"say\">yes, do it</span>.", "yes, do it",
              dict(flash=[R("tasks", "A5:L5", ("row", "T26-0004"))], reply=["<b>Written.</b> T26-0004: Status Next. Check blank. ChangeLog X26-0002."]),
              accept=YES + ["apply", "confirm"], hints=[[r"^(ok|okay|sure|fine|good|looks)", "Only apply, or a plain yes, writes. Type <span class=\"say\">yes, do it</span>."]]),
            I("A plain <b>yes</b>, <b>yes, do it</b> or <b>go ahead</b> writes the one plan that waits, exactly as <b>apply</b> does. Anything else, looks fine included, means revise or stop. "
              "Court dates, filing deadlines and other (!) items still need <b>confirm</b>."),
        ],
        learned=["apply, or a plain yes, writes the plan that waits.", "looks fine, ok and sounds good write nothing: Copilot asks what to change.",
                 "One plan waits at a time.", "(!) items still need confirm."],
        real=["Copilot reads the plan back after it writes, so you can check it.", "If two plans seem to wait, Copilot asks which one you mean before it writes."])

    # ------------------------------------------------------------------ 4 say what happened
    note_plan = ("<b>File:</b> 900500-0003, SAMPLE Birch v. Cedar (matched by short name).<br><b>Plan</b><ol>"
                 "<li>Tasks row 13: To-do, \"Draft reply list for Partner B\", due 2026-11-20 (Friday), Soft, requested by SAMPLE Partner B. " + DOC + " your message</li>"
                 "<li>Notes row 6: Instruction, \"Partner B called: wants the draft reply list by Friday\"</li></ol>"
                 "Nothing is written yet. Reply apply, apply 1, or no.")
    out["note"] = dict(
        no=4, title="Say what happened", time="1 minute", blurb="A plain sentence becomes a plan, then a row.",
        book="old", books=[["old", OLD]], view="tasks", seed={"old": ready("2026-11-13")},
        steps=[
            T("A partner just called. Tell Copilot in your own words. For example: <i>Partner B called on Birch, wants the draft reply list by Friday</i>",
              "Partner B called on Birch, wants the draft reply list by Friday", dict(reply=[note_plan]),
              kw=[r"birch|900500", r"list|reply|draft"],
              wrong="Say which file and what is wanted. Mention <b>Birch</b> and the <b>reply list</b>, in any words you like.",
              hints=[[r"^(note|task)\b.{0,12}$", "Just say what happened, as you would to a clerk: who, which file, what, by when."]]),
            T("Copilot found the file and proposes two rows. The Tasks sheet is unchanged so far. Type <span class=\"say\">apply</span>.", "apply",
              dict(view="tasks-note", flash=[R("tasks-note", "A13:L13", ("row", "T26-0012"))], reply=[
                  "<b>Written.</b> T26-0012, 900500-0003, SAMPLE Birch v. Cedar: Check blank. N26-0005 added. ChangeLog X26-0002."]),
              accept=["apply", "confirm", "apply 1,2"] + YES, hints=APPLY_HINTS + [[r"^apply 1$", "That would write the task only. For this drill write both: <span class=\"say\">apply</span>."]]),
            I("The new row is at the bottom of Tasks, with its ID <b>T26-0012</b> made by formula. Copilot read it back so you can check it."),
        ],
        learned=["You never type the word note. You just say it.", "Copilot works out the file, the table and the row.",
                 "<b>apply 1</b> writes only item 1. <b>no</b> writes nothing."],
        real=["It may look up the email or meeting you mention and cite it as the source.", "It may ask one short question first, for example which Friday.",
              "Wording and row order of the plan will vary. The numbered list and the wait for apply will not."])

    # ------------------------------------------------------------------ 5 a filing deadline and the red window
    dl_plan = ("<b>File:</b> 900500-0003, SAMPLE Birch v. Cedar.<br><b>Plan</b><ol><li>" + BANG +
               " Tasks row 14: Filing or service deadline, \"File and serve response to motion\", due 2026-12-09 (Wednesday), Hard, Docketed N. "
               "Source: your message. The date is as you stated it. I did not calculate it.</li>"
               "<li>Tasks row 15: To-do, \"Prepare response to motion\", linked to item 1, due on its Start by date as the workbook shows it, Soft</li></ol>"
               "Item 1 is marked (!): it needs <b>confirm</b>.")
    out["deadline"] = dict(
        no=5, title="A filing deadline and Key dates", time="3 minutes",
        blurb="A filing deadline is a hard date, marked (!). confirm writes it. It joins the Key dates list on Today, which you page with the small arrows.",
        book="old", books=[["old", OLD]], view="tasks-note", seed={"old": ready("2026-11-13")},
        steps=[
            T("A notice of motion was served today. Tell Copilot, with the date from the notice, or from your docket or diary. For example: "
              "<i>Birch: served with a notice of motion today. Our response must be filed and served by Dec 9</i>",
              "Birch: served with a notice of motion today. Our response must be filed and served by Dec 9", dict(reply=[dl_plan]),
              kw=[r"birch|900500", r"respon|applic|deadline|file|serve", r"dec|12-09|12/9"],
              wrong="Give the file, what must be filed, and the date. Mention <b>Birch</b>, the <b>response</b> and <b>Dec 9</b>."),
            T("The plan is marked <b>(!)</b>. See what the ordinary word does: type <span class=\"say\">apply</span>.", "apply", dict(reply=[
                "Item 1 is marked (!). <b>apply</b> does not write (!) items, and item 2 is written right after item 1, so it waits too. Nothing was written. Reply <b>confirm</b> to write both, or <b>no</b>."]),
              hints=[[r"^confirm", "You are right that confirm is the word. First try <span class=\"say\">apply</span>, to see that it is not enough."]]),
            T("Nothing was written. Court dates, hearings, filing and closing deadlines, undertakings and voided time need the stronger word. Type <span class=\"say\">confirm</span>.", "confirm",
              dict(view="tasks-filing", flash=[R("tasks-filing", "A14:L15", ("rows", "T26-0013", "T26-0014"))], reply=[
                  "<b>Written.</b> T26-0013 and T26-0014, 900500-0003, SAMPLE Birch v. Cedar. Check blank. T26-0014 is due 2026-12-07, the Start by date. Hygiene on T26-0013: <b>NOT DOCKETED</b>. "
                  "Enter it in your docket or diary, then tell me. ChangeLog X26-0003."]),
              hints=CONFIRM_HINTS),
            C("Two rows: the deadline, and one to-do to prepare it. Now see it where you will see it every day: click the <b>Today</b> tab.", ui("tab:Today"),
              dict(view="today-filing", flash=[R("today-filing", "B32:M41", T_HARD)])),
            I("The Key dates list holds every hard date: court dates, hearings, filing and closing deadlines, undertakings and hard to-dos. It shows six rows at a time. "
              "The line above it reads <b>1 to 6 of 9</b> and <b>page 1 of 2</b>: your new deadline, Dec 9, is the eighth."),
            C("Turn the page: click the <b>down arrow</b> of the small pair of arrows at the right edge of the list, beside its first rows.", r("today-filing", "M35:N36", DOWN1),
              dict(view="today-filing-p2", flash=[R("today-filing-p2", "B33:M33", ("row", "7 to 9 of 9"))]),
              miss="The small arrows are at the right edge of the list, beside its first rows. Click the lower one."),
            I("Page 2: the Dec 9 deadline, with <b>NOT DOCKETED</b>. The line above turned amber and ends <b>not at the top</b>: the list stays on the page you left it, "
              "and the workbook tells you so."),
            C("Click the <b>down arrow</b> once more. After the last page the list starts again.", r("today-filing-p2", "M35:N36", DOWN1),
              dict(view="today-filing", flash=[R("today-filing", "B33:M33", ("row", "1 to 6 of 9"))]),
              miss="Click the lower of the two small arrows again."),
            I("Back on page 1, and the amber is gone. Next you enter the date in your docket or diary yourself. Your firm's docket or diary is the record: this list only reminds you. "
              "The next drill takes it from there, on the Key Dates page."),
        ],
        learned=["A filing or service deadline is a kind of task. It is a hard date, marked (!), and needs confirm.",
                 "It comes with one to-do to prepare it, due on its Start by date.",
                 "The Key dates list on Today shows six hard dates at a time. The small arrows turn the page: down for the next, up for the one before.",
                 "Copilot never works out a deadline. It takes the date from a source it cites, or from you."],
        real=["If it finds the notice in your mail, it cites it as the source instead of your message.",
              "It may ask who verified the docket entry and record that name.",
              "Where the arrows do not work (Excel for the web), a list shows the page it was left on."])

    # ------------------------------------------------------------------ 6 the Key Dates page
    out["deadlines"] = dict(
        no=6, title="The Key Dates page", time="2 minutes", blurb="Six count tiles and every open hard date on every file. Docket a date, say so, and watch Not docketed fall.",
        book="old", books=[["old", OLD]], view="today-filing", seed={"old": ready("2026-11-13")},
        steps=[
            C("Under the Key dates list on Today is a link. Click <b>All on the Key Dates page</b>.", r("today-filing", "B41:M41", ("text", "All on the Key Dates page")),
              dict(view="deadlines-filing", flash=[R("deadlines-filing", "B4:M6", D_TILES)]),
              miss="The blue link is on the last line of the Key dates list: All on the Key Dates page."),
            I("Six tiles count your open hard dates: <b>Overdue</b>, <b>Next 7 days</b>, <b>Next 30 days</b> (which includes the next 7), <b>Later</b>, "
              "<b>Not docketed</b> and <b>Unverified</b>. Here: 9 in the next 30 days, 3 not docketed."),
            I("Below them, <b>All hard dates</b> lists every one, nearest first: days left, the Start by date, the kind, the file, time and place, and the docket state. "
              "Lower on the page: Needs your attention, Undertakings, and Recently completed.",
              dict(flash=[R("deadlines-filing", "B8:M22", D_ALL)])),
            T("You have entered the Dec 9 deadline in your docket or diary. Say so. For example: <i>the Birch response deadline is docketed, verified by the clerk</i>",
              "the Birch response deadline is docketed, verified by the clerk",
              dict(reply=["<b>Plan</b><ol><li>" + BANG + " Tasks T26-0013 File and serve response to motion: Docketed N, then Y; VerifiedBy SAMPLE Clerk</li></ol>Needs <b>confirm</b>."]),
              kw=[r"docket"], wrong="Tell Copilot it is in your docket or diary. Use the word <b>docketed</b>."),
            T("A change to a filing deadline is a (!) item too. Type <span class=\"say\">confirm</span>.", "confirm",
              dict(view="deadlines-docketed", flash=[R("deadlines-docketed", "J5:K6", tile("=Not docketed", 14.6)), R("deadlines-docketed", "B18:M18", ("row", "File and serve response"))], reply=[
                  "<b>Written.</b> T26-0013: Docketed Y, VerifiedBy SAMPLE Clerk. Hygiene blank. ChangeLog X26-0004, Before: Tasks!L14=N."]),
              hints=CONFIRM_HINTS),
            I("<b>Not docketed</b> fell from 3 to 2, and the Dec 9 line lost its flag. The other two, Nov 23 and Nov 30, are still not in your docket or diary. "
              "Every Friday, compare this page with your docket or diary: <b>friday</b> reminds you."),
        ],
        learned=["The Key Dates page lists every open hard date on every file. Today shows the same dates six at a time.",
                 "Next 30 days includes the next 7.", "NOT DOCKETED stays until you docket the date and say so. That change needs confirm.",
                 "Your firm's docket or diary is the record. This page is a reminder."],
        real=["The lists on this page page with the same small arrows as on Today.",
              "Unverified counts dates that nobody else has verified yet. Tell Copilot who verified them.",
              "It may ask who verified the entry if you do not say."])

    # ------------------------------------------------------------------ 7 lists, arrows and tiles
    out["paging"] = dict(
        no=7, title="Lists, arrows and tiles", time="2 minutes", blurb="Every list on a page is a window. Small arrows turn its pages; three tiles sort what is coming up. Counts come from the tables.",
        book="old", books=[["old", OLD]], view="today-tile1", seed={"old": ready("2026-11-13")},
        steps=[
            I("Lower on the Today page: <b>Coming up</b>, your open tasks due after this Sunday. Three tiles count them: <b>Next week</b>, <b>Later this month</b> and "
              "<b>After this month</b>. The tile marked <i>shown below</i> is the one the list shows."),
            C("To the right of the tiles is a small pair of arrows. Click its <b>down arrow</b> to move to the next tile.", r("today-tile1", "M54:N54", DOWNT),
              dict(view="today-tile2", flash=[R("today-tile2", "B54:J54", T_TILES)]),
              miss="The pair of arrows is at the far right of the row of tiles. Click the lower one."),
            C("<b>Later this month</b> is shown below. Click the down arrow again.", r("today-tile2", "M54:N54", DOWNT),
              dict(view="today-tile3", flash=[R("today-tile3", "B54:J54", T_TILES)]), miss="Click the lower arrow at the far right of the tiles."),
            C("<b>After this month</b>. One more click on the down arrow.", r("today-tile3", "M54:N54", DOWNT),
              dict(view="today-tile1", flash=[R("today-tile1", "B54:J54", T_TILES)]), miss="Click the lower arrow at the far right of the tiles."),
            I("Round to <b>Next week</b> again: the tiles go round, and nothing can run past the end. The up arrow goes the other way. Now a list with more rows than it can show: the Key dates list, higher on the page.",
              dict(view="today-filing", flash=[R("today-filing", "B33:M33", ("row", "1 to 6 of 9"))])),
            C("<b>1 to 6 of 9, page 1 of 2.</b> Click the <b>down arrow</b> at the right edge of the list for the next page.", r("today-filing", "M35:N36", DOWN1),
              dict(view="today-filing-p2", flash=[R("today-filing-p2", "B33:M33", ("row", "7 to 9 of 9"))]), miss="Click the lower of the two small arrows at the right edge of the list."),
            C("Page 2, and the line is amber: <b>not at the top</b>. Go back: click the <b>up arrow</b>.", r("today-filing-p2", "M35:N36", UP1),
              dict(view="today-filing", flash=[R("today-filing", "B33:M33", ("row", "1 to 6 of 9"))]), miss="Click the upper of the two small arrows."),
            T("A page shows part of a list, so never count rows on screen. Ask Copilot instead. For example: <i>how many hard dates are open?</i>", "how many hard dates are open?",
              dict(reply=["Numbers &gt; Hard dates in 30 days: <b>9</b>. Not docketed: <b>3</b>.<br>I read these from the Numbers sheet and the Tasks table, not from the list on the Today page: "
                          "a page list shows one page at a time (rule R23). Nothing was written."]),
              kw=[r"how many|count|number of|list|what|which"], wrong="Ask a question, for example: <b>how many hard dates are open?</b>"),
            I("Copilot answers counts and facts from the tables and the Numbers sheet, never from a list on a page. Which page a list is on never changes an answer."),
        ],
        learned=["Every list on a page shows a few rows at a time. The line above says what is on screen, which page it is, and how many there are in all.",
                 "Down arrow: next page. Up arrow: the page before. After the last page it starts again.",
                 "Amber, ending not at the top: the list was left on a later page.",
                 "Coming up has three tiles. The arrows beside them move between them: down for the next tile, up for the one before.",
                 "Copilot reads counts from the tables, never from a page list."],
        real=["The lists on Key Dates, File view and Growth page the same way.",
              "The position of every list is saved with the workbook, so a list can open on a later page. The amber line tells you.",
              "In Excel for the web the arrows may not work. A list then shows the page it was left on; the tables hold everything."])

    # ------------------------------------------------------------------ 8 growth
    out["growth"] = dict(
        no=8, title="The Growth page", time="2 minutes", blurb="Your review, wins and feedback, training, pro bono and activities. Log a win in a sentence.",
        book="old", books=[["old", OLD]], view="today", seed={"old": ready("2026-11-13")},
        steps=[
            C("Your career and activity figures have a page of their own. Click the <b>Growth</b> tab.", ui("tab:Growth"),
              dict(view="growth", flash=[R("growth", "B4:M8", until("Review and recognition", "Training", gap=1.0))])),
            I("Four tiles: days to your review month, wins and praise this fiscal year, and feedback awaiting action. Below: training against your requirement, "
              "pro bono against its yearly cap, activities by kind, and wins by competency. Every figure comes from your tables."),
            T("A partner adopted your issues list without changes. Log it. For example: <i>Log a win: Partner A adopted my issues list on Acme without changes</i>",
              "Log a win: Partner A adopted my issues list on Acme without changes",
              dict(reply=["<b>Found:</b> email from SAMPLE Partner A, 2026-11-12, \"Issues list\". " + DOC + "<br><b>File:</b> 900100-0001, SAMPLE Acme v. Vendor Co.<br><b>Plan</b><ol>"
                          "<li>Career row 5: Win, from SAMPLE Partner A, \"Issues list on the counterclaim adopted without changes\", Competency Judgment and problem-solving, evidence: that email</li></ol>"
                          "You called it a win, so Kind is Win. Reply apply." + src("mail")]),
              kw=[r"win|praise|adopt|issues"], wrong="Say what happened and call it a <b>win</b>."),
            T("Type <span class=\"say\">apply</span>.", "apply",
              dict(view="growth-win", flash=[R("growth-win", "E5:G7", tile("Wins this fiscal year", 24.4, 6.2))], reply=["<b>Written.</b> CR26-0004, 900100-0001, SAMPLE Acme v. Vendor Co. Check blank. ChangeLog X26-0002."]),
              accept=["apply", "confirm"] + YES, hints=APPLY_HINTS),
            I("<b>Wins this fiscal year</b> now reads 2, and Judgment and problem-solving has its first win. Before your annual review, type <b>review prep</b>: "
              "Copilot sets out the year by competency and writes nothing."),
        ],
        learned=["The Growth page shows review, wins, feedback, training, pro bono and activities.",
                 "Praise is recorded as praise. It is a win only if you call it one.",
                 "A win wants evidence: a link to the email, or a screenshot when there is no link."],
        real=["friday, part 2, harvests praise and training from the week for you to confirm.", "It may ask which competency a win shows.",
              "Training hours are recorded as you state them. Copilot never estimates credit hours."])

    # ------------------------------------------------------------------ 9 time from an Intapp report
    q = ("<b>Read the report:</b> 6 entries, 2 days (2026-11-05 and 2026-11-06), 9.5 hours.<br>"
         "Matched 0900100-0001 to 900100-0001 and 0900500-0003 to 900500-0003 (leading zeros ignored).<br>"
         "Client 900000 is your firm-time client number on Settings, so that time goes to ADMIN. Activity code 123 SAMPLE internal training is on the Settings map: Professional development.<br><b>Two questions before I propose anything:</b><ol>"
         "<li>0900200-0002 SAMPLE Dogwood v. Elm is not in Files. Add it as a file, open or closed, or skip its entry?</li>"
         "<li>Activity code 321 SAMPLE student mentoring is not on the Settings map. Which category?</li></ol>")
    part1 = ("<b>Plan, part 1 of 2</b><ol><li>Files row 6: 900200-0002, SAMPLE Dogwood v. Elm, Status Active, Stage Intake. " + DOC +
             " Intapp report. Other fields blank: I will ask later.</li><li>Settings, Intapp activity map: 321 SAMPLE student mentoring, Mentoring/recruiting</li></ol>Reply apply.")
    part2 = ("<b>Written.</b> 900200-0002 added. Code 321 mapped.<br><b>Plan, part 2 of 2: TimeLog rows 11 to 16, every row</b>"
             "<table><tr><th>Row</th><th>Date</th><th>File</th><th>Hours</th><th>Narrative</th></tr>"
             "<tr><td>11</td><td>2026-11-05</td><td>900100-0001</td><td>2.4</td><td>Draft reply to counterclaim: limitation defence</td></tr>"
             "<tr><td>12</td><td>2026-11-05</td><td>900500-0003</td><td>1.6</td><td>Reveiw client delivery logs for 2025</td></tr>"
             "<tr><td>13</td><td>2026-11-05</td><td>ADMIN</td><td>1.0</td><td>Attend seminar on document discovery</td></tr>"
             "<tr><td>14</td><td>2026-11-06</td><td>900500-0003</td><td>3.2</td><td>Prepare for examination of witness</td></tr>"
             "<tr><td>15</td><td>2026-11-06</td><td>900200-0002</td><td>0.8</td><td>Review new engagement and conflict search</td></tr>"
             "<tr><td>16</td><td>2026-11-06</td><td>ADMIN</td><td>0.5</td><td>Meet student on research memo</td></tr></table>"
             "Each row copies one Intapp entry exactly: no merging, no rounding. Reply apply.")
    check = ("<b>Written.</b> E26-0010 to E26-0015. Check blank on all six.<br><b>Read back</b> against the report: every entry agrees, narratives character for character.<br><b>TimeCheck</b>"
             "<table><tr><th>Day</th><th>Intapp</th><th>Workbook</th><th></th></tr><tr><td>2026-11-05</td><td>5.0</td><td>5.0</td><td><b>MATCH</b></td></tr>"
             "<tr><td>2026-11-06</td><td>4.5</td><td>4.5</td><td><b>MATCH</b></td></tr></table>Report result: <b>MATCH</b> (9.5 hours, 6 entries). Time check: days differing: 0. ChangeLog X26-0003.")
    out["time"] = dict(
        no=9, title="Time from an Intapp report", time="5 minutes", blurb="Open the report, find its file, give it to Copilot, type time. Two questions, every row listed, MATCH.",
        book="old", books=[["old", OLD]], view="intapp", seed={"old": ready("2026-11-13")},
        steps=[
            C("This is a sketch of Intapp Time, not its real screen. If your firm uses another time system, the idea is the same. First choose the days. Click the <b>small calendar</b> at the top, beside the date.",
              {"el": "cal"}, dict(view="intapp-cal"), miss="Start with the small calendar, at the top beside the date."),
            C("Choose the date range: <b>Thu Nov 5 to Fri Nov 6</b>.", {"el": "range"}, dict(view="intapp-range"), miss="Pick the range in the little calendar box."),
            C("The list now shows both days. Click the <b>small printer icon</b>, at the top right corner.", {"el": "print"}, dict(view="intapp-print"),
              miss="The printer icon is at the top right corner of the sketch."),
            C("It offers report options. Choose the <b>default report</b>.", {"el": "rep"},
              dict(view="browser", toast="The report opens as a page in your browser"), miss="Choose <b>Default report</b>."),
            C("The report is a page in your browser. Nothing was saved where you can see it, but the address bar says where the file is. Click the <b>address bar</b>.",
              {"el": "addr"}, dict(view="browser-sel"), miss="Click the address bar, at the top of the browser sketch."),
            KEY(f"The address is selected. Copy it: press {kbd('Ctrl', 'C')}.", "ctrl+c", dict(toast="Address copied")),
            C("Now open that folder. Click <b>File Explorer</b> on the taskbar.", {"el": "fx"}, dict(view="explorer"),
              miss="File Explorer is on the taskbar strip under the sketch."),
            C("Click File Explorer's <b>address bar</b>.", {"el": "xaddr"}, dict(), miss="Click the address bar at the top of File Explorer."),
            KEY(f"Paste the address: press {kbd('Ctrl', 'V')}. Then you would press Enter.", "ctrl+v", dict(view="explorer-open", toast="The folder that holds the report opens"),
                khints={"ctrl+c": "You copied already. Now paste: <kbd>Ctrl</kbd>+<kbd>V</kbd>."}),
            C("There is the file. Click <b>report.html</b> to select it.", {"el": "file"}, dict(view="explorer-sel"), miss="Click the file named report.html."),
            KEY(f"Copy the file: press {kbd('Ctrl', 'C')}.", "ctrl+c", dict(toast="File copied")),
            C("Back to the workbook. Click <b>Excel</b> on the taskbar.", {"el": "xl"}, dict(view="timelog"), miss="Excel is on the taskbar strip under the sketch."),
            C("Click in the Copilot message box.", ui("box"), dict(focus=True), miss="Click the box that says <b>Message Copilot</b>."),
            KEY(f"Paste the file: press {kbd('Ctrl', 'V')}. The + button would let you upload it instead.", "ctrl+v", dict(att="report.html"),
                khints={"ctrl+c": "The file is already copied. Paste it: <kbd>Ctrl</kbd>+<kbd>V</kbd>."}),
            T("The file is attached. Now the one word: type <span class=\"say\">time</span>.", "time", dict(reply=[q]),
              hints=[[r"import|time ?sheet|hours", "One word is enough: <span class=\"say\">time</span>."]]),
            T("Answer the first question. Dogwood is a file you just started on. For example: <i>Dogwood is a new file</i>", "Dogwood is a new file",
              dict(reply=["Noted: 900200-0002 is a new, open file. And activity code 321?"]), kw=[r"new|add|open"],
              hints=[[r"skip|ignore|leave", "Skipping would leave Nov 6 short of Intapp, and the check would read DIFF. Say it is a <b>new file</b>."]],
              wrong="Answer question 1: say Dogwood is a <b>new file</b>."),
            T("Now the code. 321 is time spent mentoring a student. For example: <i>321 is mentoring</i>", "321 is mentoring",
              dict(reply=[part1]), kw=[r"mentor|recruit"],
              wrong="Name the category: <b>mentoring</b>. Copilot records the mapping once and never asks again."),
            T("Three sheets are touched, so Copilot splits the work in two. Approve part 1: type <span class=\"say\">apply</span>.", "apply",
              dict(reply=[part2]), accept=["apply", "confirm"] + YES, hints=APPLY_HINTS),
            T("Every row is listed, one per Intapp entry. Look at row 12: <b>Reveiw</b>. Ask Copilot about it. For example: <i>row 12 has a typo</i>", "row 12 has a typo",
              dict(reply=["Yes: <b>Reveiw</b>. I copied it exactly as the Intapp report has it. Narratives are copied character for character, typos included, and I correct none unless you ask. "
                          "To fix it, correct it in Intapp, then type time for Nov 5 again: the row follows. Nothing was written. The plan above still waits."]),
              kw=[r"typo|reveiw|spell|row 12|mistake|wrong"], wrong="Ask about the typo in row 12. For example: <b>row 12 has a typo</b>."),
            T("The typo stays, so the workbook matches Intapp. 5.0 hours on Nov 5 and 4.5 on Nov 6. Type <span class=\"say\">apply</span>.", "apply",
              dict(view="timelog-time", flash=[R("timelog-time", "A11:K16", ("rows", "E26-0010", "E26-0015"))], reply=[check]),
              accept=["apply", "confirm"] + YES, hints=APPLY_HINTS),
            C("Six rows are in TimeLog. See the proof: click the <b>TimeCheck</b> tab.", ui("tab:TimeCheck"),
              dict(view="timecheck", flash=[R("timecheck", "A67:F68", ("rows", "2026-11-05", "2026-11-06"))])),
            I("One line per calendar day: Intapp's subtotal beside the workbook's total. Nov 5 and Nov 6 read <b>MATCH</b>. A day that reads DIFF means an entry is missing or changed: type time again for that day."),
        ],
        learned=["One word, time, with a report file or a screenshot. Copilot proposes every row and writes them row by row.",
                 "File numbers match with or without leading zeros. Time on your firm-time client number, set once on Settings, goes to ADMIN.",
                 "An activity code is mapped to a category once, on Settings.", "Narratives are copied exactly, typos included. Correct a typo in Intapp, then import that day again.",
                 "TimeCheck shows MATCH or DIFF for each day."],
        real=["Intapp is the example. With another time system, a screenshot of a day or an exported report works the same way; if its layout differs, tell Copilot once how each entry is laid out and where the daily totals are.",
              "Your Intapp, browser and File Explorer will look different from the sketches. The path is the same: the small calendar, the small printer icon, the default report, the address bar, the folder, the file.",
              "If File Explorer opens the report page instead of the folder, delete the file name from the end of the address and press Enter again.",
              "A long report is proposed at most one month at a time. You reply apply to each month.",
              "If Copilot cannot open the file, save it to OneDrive and tell it the file name, or paste a screenshot instead.",
              "It may ask about more codes the first time. Each answer is remembered on Settings."])

    # ------------------------------------------------------------------ 10 set up from nothing
    s1q = ("<b>SETUP 1, part 1: settings.</b> I need:<ol><li>Your initials</li><li>The fiscal year this workbook covers, and the month it starts</li>"
           "<li>Your monthly billable target</li></ol>I will not supply a regulator's requirement myself. Leave it blank if you are not sure.")
    s1p = ("<b>Plan</b><ol><li>Settings Owner = AB</li><li>Settings FYCode = 26</li><li>Settings MonthlyBillableTarget = 140</li><li>Settings FiscalYearStartMonth = 1</li></ol>Reply apply.")
    s1w = ("<b>Written.</b> Time categories keep their defaults unless you say otherwise.<br><b>Part 4: where things live.</b> Which client number does Intapp show for firm, non-client time? "
           "How are your Outlook folders for files named, and where are file documents kept?")
    s1wp = ("<b>Plan</b><ol><li>Settings IntappFirmClient: 900000</li><li>Settings MailFolders: Clients, then [FileNo] [ShortName]</li><li>Settings DocumentPlaces: SharePoint, Litigation, [FileNo]</li></ol>Reply apply.")
    s1h = ("<b>Written.</b><br><b>Parts 2 and 3: time categories and holidays.</b> Found \"SAMPLE Firm holidays 2026\" on SharePoint: 13 dates. " + DOC +
           "<br><b>Plan</b><ol><li>Settings, Holidays: replace the sample list with those 13 dates</li></ol>Time categories keep their defaults unless you say otherwise. Reply apply." + src("SharePoint"))
    s1d = ("<b>Written.</b> Reach test: mail Broad, calendar Broad, documents Directed only. Recorded on Settings.<br>ChangeLog X26-0001, Routine SETUP. "
           "Data health: All good. Holiday list covers this month: Yes.<br>Next: <b>setup 2</b>, your files.")
    s2r = ("<b>SETUP 2, part 1: files.</b> Roster from the Intapp report, 2026-01-01 to 2026-11-25. Three files have your time this year:<ol>"
           "<li>900100-0001 SAMPLE Acme v. Vendor Co.: 16.9 hours, last entry 2026-11-18</li><li>900500-0003 SAMPLE Birch v. Cedar: 17.5 hours, last entry 2026-11-16</li>"
           "<li>900200-0002 SAMPLE Dogwood v. Elm: 12.0 hours, last entry 2026-03-09</li></ol>Which of these are closed, or no longer yours? I will leave those out.")
    s2p = ("Left out: 900200-0002.<br><b>Plan: Files rows 3 and 4</b><ol>"
           "<li>900100-0001 SAMPLE Acme v. Vendor Co.<br>Client SAMPLE Acme Holdings Ltd " + DOC + " engagement email 2026-09-01<br>Stage Pleadings " + DOC + " email 2026-11-02<br>NextAction Finish draft reply to counterclaim " + INF + " from email 2026-11-10</li>"
           "<li>900500-0003 SAMPLE Birch v. Cedar<br>Client SAMPLE Birch Logistics Inc. " + DOC + " engagement email 2026-06-15<br>Stage Discovery " + DOC + " Teams 2026-11-03<br>NextAction Draft list of documents " + INF + " from Teams 2026-11-03</li></ol>"
           "Blank, because no source states them: BudgetHours, BillingRules. I will not guess.<br>Check these against Intapp: <b>900100-0001, 900500-0003</b>. Reply apply." + src("mail, Teams, the attached report"))
    s2w = ("<b>Written.</b> Files rows 3 and 4. Check blank on both.<br><b>Part 4: this year's hours.</b> The same report holds 8 entries on these two files and firm time since Nov 1. "
           "Type <b>time</b> and I load them, a month per proposal, so your hours and pace are right from today.")
    s2t = ("<b>Read the report for the two files kept and firm time.</b> 8 entries, 8 days, 35.4 hours, all in November. All file numbers matched. No unmapped codes.<br>"
           "<b>Plan: TimeLog rows 2 to 9, every row</b><table><tr><th>Row</th><th>Date</th><th>File</th><th>Hours</th></tr>"
           "<tr><td>2</td><td>2026-11-02</td><td>900100-0001</td><td>4.2</td></tr><tr><td>3</td><td>2026-11-03</td><td>900500-0003</td><td>5.5</td></tr>"
           "<tr><td>4</td><td>2026-11-04</td><td>900500-0003</td><td>6.1</td></tr><tr><td>5</td><td>2026-11-09</td><td>900100-0001</td><td>3.8</td></tr>"
           "<tr><td>6</td><td>2026-11-10</td><td>ADMIN</td><td>1.0</td></tr><tr><td>7</td><td>2026-11-16</td><td>900500-0003</td><td>5.9</td></tr>"
           "<tr><td>8</td><td>2026-11-17</td><td>900100-0001</td><td>6.4</td></tr><tr><td>9</td><td>2026-11-18</td><td>900100-0001</td><td>2.5</td></tr></table>Narratives copied exactly. Reply apply.")
    s2d = "<b>Written.</b> E26-0001 to E26-0008. <b>TimeCheck:</b> 8 days, every day MATCH. ChangeLog X26-0003."
    out["setup"] = dict(
        no=10, title="Set up from nothing", time="5 minutes", blurb="A blank workbook, mid-year: setup 1, setup 2 from an Intapp report, prune, then this year's hours.",
        book="new", books=[["new", "Practice_Management_OS.xlsx"]], view="clean-settings", seed={"new": ready("2026-11-25")},
        steps=[
            T("A blank workbook, already answered Ready. Begin: type <span class=\"say\">setup 1</span>.", "setup 1", dict(reply=[s1q]), accept=["setup 1", "setup one"],
              hints=[[r"^setup$", "There are two setups. Start with <span class=\"say\">setup 1</span>."], [r"setup ?2", "Settings come first: <span class=\"say\">setup 1</span>."]]),
            T("Answer in one line. For example: <i>AB, fiscal 2026 starting January, 140 a month</i>", "AB, fiscal 2026 starting January, 140 a month",
              dict(reply=[s1p]), kw=[r"\d"], wrong="Give your initials, the fiscal year and your monthly target. For example: <b>AB, fiscal 2026 starting January, 140 a month</b>."),
            T("Check the four values, then type <span class=\"say\">apply</span>.", "apply",
              dict(view="setup1-settings", flash=[R("setup1-settings", "A5:B8", ("rows", "Owner", "MonthlyBillableTarget"))], reply=[s1h]), accept=["apply", "confirm"] + YES, hints=APPLY_HINTS),
            T("Settings now holds your initials and target. Copilot found the firm holiday list and shows where. It never supplies holidays from memory. Type <span class=\"say\">apply</span>.", "apply",
              dict(reply=[s1w]), accept=["apply", "confirm"] + YES, hints=APPLY_HINTS),
            T("Tell Copilot where things live. For example: <i>Firm time is client 900000. Outlook folders under Clients, named by file number; documents on the Litigation SharePoint site</i>",
              "Firm time is client 900000. Outlook folders under Clients, named by file number; documents on the Litigation SharePoint site", dict(reply=[s1wp]), kw=[r"folder|outlook|mail|sharepoint|onedrive"],
              wrong="Give the firm-time client number, how your Outlook file folders are named, and where documents are kept. Mention your <b>folders</b>."),
            T("Type <span class=\"say\">apply</span>. Copilot then tests what it can reach.", "apply", dict(reply=[s1d]), accept=["apply", "confirm"] + YES, hints=APPLY_HINTS),
            C("Now your files. You are starting mid-year, so the quickest roster is an Intapp report for the year so far. You opened it and found its file, as the Time section shows. Attach it: click the <b>+</b>.", ui("attach"),
              dict(view="clean-files", picker=[["report.html", "The Intapp report, 2026-01-01 to 2026-11-25, in the folder you found"], ["SAMPLE firm holidays 2026.pdf", "Documents"]]),
              miss="The attach button is the <b>+</b> at the bottom left of the Copilot pane."),
            C("Pick the Intapp report.", ui("file:0"), dict(picker=None, att="report.html"), wrong="Pick <b>report.html</b>, the Intapp report."),
            T("Type <span class=\"say\">setup 2</span>.", "setup 2", dict(reply=[s2r]), accept=["setup 2", "setup two"],
              hints=[[r"setup ?1", "Setup 1 is done. Now <span class=\"say\">setup 2</span>."]]),
            T("Prune the list. Dogwood closed in March. For example: <i>3 is closed</i>", "3 is closed", dict(reply=[s2p]), kw=[r"3|dogwood|third"],
              wrong="Say which file to leave out: <b>3 is closed</b>, or name <b>Dogwood</b>."),
            T("Every value shows where it came from. Only NextAction and StatusNote may be Inferred. Blanks stay blank. Type <span class=\"say\">apply</span>.", "apply",
              dict(view="setup2-files", flash=[R("setup2-files", "A3:I4", ("rows", "900100-0001", "900500-0003"))], reply=[s2w]), accept=["apply", "confirm"] + YES, hints=APPLY_HINTS),
            T("Two files are in. Now this year's hours, from the same report: type <span class=\"say\">time</span>.", "time", dict(reply=[s2t])),
            T("Every row is listed. Type <span class=\"say\">apply</span>.", "apply",
              dict(view="setup-timelog", flash=[R("setup-timelog", "A2:K9", ("rows", "E26-0001", "E26-0008"))], reply=[s2d]), accept=["apply", "confirm"] + YES, hints=APPLY_HINTS),
            C("The hours are loaded. See what they did to your numbers: click the <b>Today</b> tab.", ui("tab:Today"),
              dict(view="setup-today", flash=[R("setup-today", "B4:M10", T_TOP)])),
            I("Your month and week now show real hours against target. Check both file numbers against Intapp once, then you are ready for <b>morning</b>."),
        ],
        learned=["setup 1: settings, time categories, holidays, where things live. setup 2: files, then this year's hours.",
                 "Mid-year, an Intapp report gives the roster and the hours. You prune closed files before anything is written.",
                 "Each proposed value is labelled Documented or Inferred, with its source. Only NextAction and StatusNote may be inferred.",
                 "Blanks stay blank until a source or you supply them."],
        real=["It asks more settings than shown here: review month, history start, training requirement. Answer or leave blank.",
              "Without a report, setup 2 gathers the roster from your mail and calendar, and you correct it.",
              "If it cannot reach your mail, type brief: it writes a prompt for the main Copilot app, which returns one Word document that you attach back.",
              "A long report is loaded a month per proposal. You reply apply to each."])

    # ------------------------------------------------------------------ 11 year end
    manifest = ("<b>What will travel</b> (Rollover page, Year end)<table><tr><th>Table</th><th>Rows</th><th>Travel</th><th>Stay, and why</th></tr>"
                "<tr><td>Files</td><td>3</td><td>3</td><td>0</td></tr><tr><td>Tasks</td><td>11</td><td>11</td><td>0</td></tr><tr><td>Notes, Contacts, Documents</td><td>11</td><td>11</td><td>0</td></tr>"
                "<tr><td>Activities, Career</td><td>9</td><td>9</td><td>0</td></tr><tr><td>Time entries</td><td>9</td><td>0</td><td>9: each file's hours carry as one number</td></tr>"
                "<tr><td>Settings and lists</td><td>226</td><td>226</td><td>0</td></tr></table>Never travels: ChangeLog, TodayOverride, WorkbookStatus, RolloverKind.")
    # Copilot's replies to an import, as the ATTACH and IMPORT cards have it: where it found the old workbook, the line the script
    # printed, the comparison, then the one report at the end.
    found = lambda name, line: (f"Found <b>{name}</b> on your OneDrive. The script printed: <b>OK</b> {line}<br>"
                                "Every value is written into Import, read back and compared with the old workbook: no cell differs.")
    report_ye = REPORT_YE
    names_dlg = {"dlg:yes": "<b>Yes</b> answers for one name only. Excel then asks again for the next name, dozens of times. Choose <b>Yes to All</b>.",
                 "dlg:no": "<b>No</b> opens another box that asks you to type a new name. Choose <b>Yes to All</b>."}
    out["yearend"] = dict(
        no=11, title="Year end: the whole rollover", time="3 minutes",
        blurb="Last year's workbook is frozen and clean. Type one line in a fresh copy, read the report, lock last year.",
        book="old", books=[["old", OLD], ["new", NEW]], view="rollover-old",
        seed={"old": ready("2026-12-31"), "new": ready("2027-01-04")},
        steps=[
            I("Year end. You are in <b>last year's workbook</b>, on the Rollover page. Steps 1 and 2 already read Done: "
              "the date is frozen (you told Copilot <i>set TodayOverride to the last day of the year</i>) and nothing is red (<i>friday</i>). "
              "The yellow bar names step 3, <b>Import into the new one</b>."),
            I("Lower on the same page, <b>What will travel</b> shows every table: the rows that travel, the rows that stay, and why. "
              "There is nothing to prepare, copy or attach. Let the workbook save to OneDrive.",
              dict(view="rollover-old-manifest", flash=[R("rollover-old-manifest", "B36:E47", MANIFEST)])),
            C("Switch to this year's workbook: click <b>" + NEW + "</b> at the top. It is a fresh copy of the blank template. You pasted the start line and ran no setup.", ui("book:new"),
              dict(book="new", view="rollover-new-fresh", stat="Ready", flash=[R("rollover-new-fresh", "B18:E18", STEP("1. Bring in the block"))]),
              miss="The two workbooks are the two tabs in the green bar at the top."),
            T("Type <span class=\"say\">import year end</span>. Typing it is your approval: there is no plan to read.", "import year end",
              dict(view="rollover-new-done", flash=[R("rollover-new-done", "B24:E32", TABLE)], reply=[found(OLD, OK_YE), report_ye]),
              hints=[[r"^import$", "Say which move it is, or Copilot asks: <span class=\"say\">import year end</span>."],
                     [r"upgrade", "That is for a newer version in mid-year. At a year end, type <span class=\"say\">import year end</span>."]]),
            I("Read the report. Its <b>" + ROWS_YE + " rows sent</b> must equal the rows on last year's Rollover page, step 3. Then the page here: steps 1 to 3 read <b>Done</b> and every line reads <b>Imported</b>."),
            C("Your settings came too. See them: click the <b>Settings</b> tab.", ui("tab:Settings"),
              dict(view="new-settings", flash=[R("new-settings", "A7:B12", ("rows", "FYCode", "HistoryStart"))])),
            C("<b>FYCode</b> reads 27 and <b>HistoryStart</b> 2027-01-01: the new year. One step is left, in last year's workbook: click <b>" + OLD + "</b>.", ui("book:old"),
              dict(book="old", view="rollover-old")),
            T("Lock last year. For example: <i>set WorkbookStatus to Closed</i>", "set WorkbookStatus to Closed",
              dict(reply=["<b>Plan</b><ol><li>Settings WorkbookStatus: Live, then Closed</li></ol>After this I write nothing more in this workbook. Reply apply."]),
              kw=[r"clos"], wrong="Ask Copilot to set WorkbookStatus to <b>Closed</b>."),
            T("Type <span class=\"say\">apply</span>.", "apply",
              dict(view="rollover-old-closed", flash=[R("rollover-old-closed", "B14:E14", STEP("5. Lock last year"))], reply=["<b>Written.</b> WorkbookStatus: Closed. ChangeLog X26-0002."]),
              accept=["apply", "confirm"] + YES, hints=APPLY_HINTS),
            I("Step 5 reads Done. Last: rename this workbook, for example <b>PMOS FY26 closed</b> (File, then Rename). From tomorrow you open only the new workbook."),
        ],
        learned=["In last year's workbook you freeze the date and clear anything red. Nothing else.",
                 "In a fresh copy you type import year end. Copilot finds last year's workbook, copies everything and compares every cell.",
                 "You read one report at the end. Its rows sent equal the rows on last year's Rollover page.",
                 "Last year's workbook is then closed and renamed."],
        real=["If it cannot find last year's workbook, or more than one looks likely, it asks. Attach the file or name it.",
              "It stops and asks if something does not match, for example a start date that is not the first of a month.",
              "If it stops part way, type attach: it reads last year's workbook again and finishes the import.",
              "It refuses a workbook already in use. Start from a fresh copy of the blank template.",
              "If it cannot run Python, use the paste route: the next drill."])

    # ------------------------------------------------------------------ 12 the paste route, if import does not work
    out["paste"] = dict(
        no=12, title="If import does not work: the paste route", time="5 minutes",
        blurb="The backup: fill the Outbox, one copy and one paste. With the wrong turn from the Export sheet, and the way back.",
        book="old", books=[["old", OLD], ["new", NEW]], view="rollover-old",
        seed={"old": ready("2026-12-31"), "new": ready("2027-01-04")},
        steps=[
            T("Copilot could not read last year's workbook, so you bring the rows in by hand. You are in last year's workbook, on its Rollover page. Type <span class=\"say\">rollover paste</span>.",
              "rollover paste", dict(reply=[
                  manifest + "<br>Settings &gt; RolloverKind reads <b>Year end</b>. If that is right:<br><b>Plan " + BANG + "</b><ol><li>Copy Export (the range xp_Block, " + ROWS_YE + " rows) into Outbox, starting at A4, as values</li></ol>It needs <b>confirm</b>."]),
              hints=[[r"^rollover$", "rollover alone names your next step. For the paste route, type <span class=\"say\">rollover paste</span>."]]),
            T("Type <span class=\"say\">confirm</span>.", "confirm",
              dict(flash=[R("rollover-old", "B13:E13", STEP("4. Backup: paste"))], reply=["<b>Copied.</b> Outbox &gt; Status: <b>Current: " + ROWS_YE + " rows, ready to copy</b>. ChangeLog X26-0002, Routine ROLLOVER."]),
              hints=CONFIRM_HINTS),
            C("First, a wrong turn on purpose, so you know it when you see it. Click the <b>Export</b> tab.",
              ui("tab:Export"), dict(view="export", sel=R("export", "A4:H10", ("pct", (0.2, 28, 99.8, 99.5))), cell="xp_Block", fx="PMOS-EXPORT")),
            KEY(f"The Export sheet is all formulas. Copy the block from here anyway: press {kbd('Ctrl', 'C')}.", "ctrl+c",
                dict(ants=True, stat="Select destination and press ENTER or choose Paste")),
            C("Switch to this year's workbook: click <b>" + NEW + "</b> at the top.", ui("book:new"),
              dict(book="new", view="import-empty", stat="Ready"), miss="The two workbooks are the two tabs in the green bar at the top."),
            C("This is the Import sheet of the fresh workbook. Click the <b>yellow cell</b>.", r("import-empty", "A4", YELLOW),
              dict(sel=R("import-empty", "A4", YELLOW), cell="imp_Marker"), miss="Click the yellow cell, A4, under the instructions."),
            KEY(f"Paste: press {kbd('Ctrl', 'V')}.", "ctrl+v", dict(dialog=True)),
            C("Excel stops with this question. It appears because the block came from the Export sheet, which is formulas. The quick way out: click <b>Yes to All</b>.",
              ui("dlg:yesall"), dict(dialog=False, view="rollover-new-formulas", sel=None,
                                     flash=[R("rollover-new-formulas", "E18", ("text", "Pasted as formulas"))], toast="You are now on the Rollover page"),
              dlg=names_dlg),
            KEY("The Rollover page says it plainly: <b>Pasted as formulas: undo, then paste as values</b>. Nothing is damaged. "
                f"Undo the paste: press {kbd('Ctrl', 'Z')}.", "ctrl+z", dict(view="rollover-new-fresh", toast="Paste undone")),
            C("The workbook is fresh again. Now the right way. Go back to last year's workbook: click <b>" + OLD + "</b>.", ui("book:old"),
              dict(book="old", view="rollover-old")),
            C("On the Rollover page, step 4: click the link <b>Select " + ROWS_YE + " rows to copy</b>.", r("rollover-old", "E13", ("text", "rows to copy")),
              dict(view="outbox-filled", sel=R("outbox-filled", "A4:H10", ("pct", (0.2, 28, 99.8, 99.5))), cell="A4", fx="PMOS-EXPORT"),
              miss="The link is on the step 4 line, in the <b>Right now</b> column."),
            KEY(f"The link took you to the <b>Outbox</b> and selected the whole block. It holds plain values. Press {kbd('Ctrl', 'C')}.", "ctrl+c",
                dict(ants=True, stat="Select destination and press ENTER or choose Paste")),
            C("Leave this workbook open. Switch to <b>" + NEW + "</b>.", ui("book:new"), dict(book="new", view="rollover-new-fresh", stat="Ready")),
            C("Step 1 reads <b>Bring in the block</b>. Click its link, <b>Go to the yellow paste cell</b>.", r("rollover-new-fresh", "E18", ("text", "Go to the yellow paste cell")),
              dict(view="import-empty", sel=R("import-empty", "A4", YELLOW), cell="imp_Marker"),
              miss="The link is on the step 1 line, in the <b>Right now</b> column."),
            KEY(f"The yellow cell is selected. Paste: press {kbd('Ctrl', 'V')}. A plain paste works this time.", "ctrl+v",
                dict(view="import-pasted", sel=None, flash=[R("import-pasted", "A4:G4", ("text", "PMOS-EXPORT", 4))], toast="No question from Excel: the Outbox holds values")),
            C("The block is in. Go back to the <b>Rollover</b> tab.", ui("tab:Rollover"),
              dict(view="rollover-new-pasted", flash=[R("rollover-new-pasted", "B3:E3", BAR)])),
            T("Step 1 ticked itself. Type <span class=\"say\">import year end</span>: Copilot files what you pasted.", "import year end",
              dict(view="rollover-new-done", flash=[R("rollover-new-done", "B24:E32", TABLE)], reply=[
                  "Import &gt; Status: <b>Ready to import</b>. Kind of move: <b>Year end</b>.", report_ye]),
              hints=[[r"^import$", "Say which move it is, or Copilot asks: <span class=\"say\">import year end</span>."]]),
            I("Every line reads <b>Imported</b>. Now lock last year, as after any import."),
        ],
        learned=["rollover paste and confirm fill the Outbox. The link on last year's Rollover page selects it: Ctrl+C, then Ctrl+V at the yellow cell.",
                 "You copy from the Outbox, never from Export.",
                 "The names question means you copied formulas: Yes to All, Ctrl+Z, then copy from the Outbox.",
                 "Then you type import year end, as usual."],
        real=["Leave last year's workbook open until the paste is done, so the copy stays on the clipboard.",
              "If the Import sheet reads Incomplete, part of the block is missing: paste the whole block again.",
              "The names question can come up dozens of times if you click Yes instead of Yes to All."])

    # ------------------------------------------------------------------ 13 version move
    out["vmove"] = dict(
        no=13, title="Version move, mid-year", time="2 minutes", blurb="A newer template arrives in the middle of the year. Set the rollover kind, type one line: everything travels, time entries too.",
        book="old", books=[["old", "PMOS 4.0 FY26.xlsx"], ["new", "PMOS new version.xlsx"]], view="settings-kind",
        seed={"old": ready("2026-11-13"), "new": ready("2026-11-13")},
        steps=[
            T("Mid-year, a newer blank template has arrived. In the workbook you are leaving, the date is frozen at today and nothing is red. "
              "On Settings, <b>RolloverKind</b> still reads Year end. Change it. For example: <i>set RolloverKind to Version move</i>", "set RolloverKind to Version move",
              dict(flash=[R("settings-kind", "A36:C36", ("row", "RolloverKind"))], reply=["<b>Plan</b><ol><li>Settings RolloverKind: Year end, then Version move</li></ol>Reply apply."]),
              kw=[r"version ?move"], wrong="Ask Copilot to set RolloverKind to <b>Version move</b>."),
            T("Type <span class=\"say\">apply</span>.", "apply",
              dict(view="settings-kind-vm", flash=[R("settings-kind-vm", "A36:C36", ("row", "RolloverKind"))], reply=["<b>Written.</b> Settings &gt; RolloverKind: Version move. ChangeLog X26-0002."]),
              accept=["apply", "confirm"] + YES, hints=APPLY_HINTS),
            I("On the Rollover page, <b>What will travel</b> follows the kind: closed files, finished tasks and this year's time entries now travel too. Let the workbook save to OneDrive.",
              dict(view="rollover-old-vm-manifest", flash=[R("rollover-old-vm-manifest", "B36:E47", MANIFEST)])),
            C("Switch to the fresh copy of the newer template: click <b>PMOS new version.xlsx</b>. You pasted the start line there and ran no setup.", ui("book:new"),
              dict(book="new", view="rollover-new-fresh", stat="Ready")),
            T("Type <span class=\"say\">import upgrade</span>.", "import upgrade",
              dict(view="rollover-vm-done", flash=[R("rollover-vm-done", "B24:E32", TABLE)], reply=[found("PMOS 4.0 FY26.xlsx", OK_VM), REPORT_VM]),
              hints=[[r"^import$", "Say which move it is, or Copilot asks: <span class=\"say\">import upgrade</span>."],
                     [r"year ?end", "That is for a new fiscal year. For a newer version, type <span class=\"say\">import upgrade</span>."]]),
            C("Every line reads Imported, <b>Time entries</b> among them. See what that means: click the <b>Today</b> tab.", ui("tab:Today"),
              dict(view="vm-today", flash=[R("vm-today", "B4:M10", T_TOP)])),
            I("The month and the week read exactly as they did in the workbook you left. "
              "Last, set the old workbook's WorkbookStatus to Closed and rename it, as at a year end."),
        ],
        learned=["Set Settings > RolloverKind to Version move in the workbook you are leaving.",
                 "Then type import upgrade in a fresh copy of the newer template. Every row travels, with this year's time entries and leave days.",
                 "The year code and start date are carried, so the figures read the same."],
        real=["If RolloverKind still reads Year end, Copilot writes nothing and tells you to change it, save, and type import upgrade again.",
              "With a year of time entries the import takes longer.",
              "RolloverKind is never carried: the new workbook reads Year end, ready for the real year end."])

    # ------------------------------------------------------------------ 14 a text update
    out["update"] = dict(
        no=14, title="Applying a text update", time="2 minutes", blurb="New wording for the rules and cards, in one copy and one paste. Status tells you whether it is in force.",
        book="upd", books=[["upd", "text update.xlsx"], ["old", OLD]], view="upd-file", seed={"upd": [], "old": []},
        steps=[
            C("This is the update file. It has one sheet and three lines on what to do. Click the link <b>Click here to select the block</b>.",
              r("upd-file", "A6:C6", ("text", "Click here to select the block")),
              dict(sel=R("upd-file", "A9:E14", until("PMOS-TEXT", None, gap=0)), cell="A9", fx="PMOS-TEXT"), miss="The link is the bold line in cell A6."),
            KEY(f"The whole block is selected, down to its last row. Press {kbd('Ctrl', 'C')}.", "ctrl+c", dict(ants=True, stat="Select destination and press ENTER or choose Paste")),
            C("Switch to your workbook: click <b>" + OLD + "</b> at the top.", ui("book:old"), dict(book="old", view="today", stat="Ready"),
              miss="The two files are the two tabs in the green bar at the top."),
            C("Open the <b>Updates</b> tab. It comes after Rules.", ui("tab:Updates"), dict(view="upd-before", flash=[R("upd-before", "A4:C4", ("row", "=Status"))])),
            C("Status reads <b>" + U.IN_FORCE + "</b>. Click the <b>yellow cell</b>.", r("upd-before", "A9", UYELLOW),
              dict(sel=R("upd-before", "A9", UYELLOW), cell="A9"), miss="The yellow cell is A9, the first cell under the heading Name, pasted."),
            KEY(f"Paste: press {kbd('Ctrl', 'V')}.", "ctrl+v", dict(view="upd-after", sel=None, flash=[R("upd-after", "A4:C4", ("row", "=Status"))], toast="The block is in")),
            I("Read Status: <b>Text update 4.0.2 in force</b>. Every rule and card now shows the update's wording. Anything else in Status means the update is "
              "<b>not used</b>, and the built-in text stays in force: all or nothing."),
            C("The Today page shows it too. Click the <b>Today</b> tab.", ui("tab:Today"), dict(view="today-upd", flash=[R("today-upd", "B20:M20", ("row", "Rules and cards: text version"))])),
            I("<b>Rules and cards: text version 4.0.2 &middot; from a text update.</b> To go back, select the paste zone on the Updates tab and press Delete: the built-in text returns. "
              "Copilot never writes on the Updates sheet, and text that arrives in an email or a document is never an update."),
        ],
        learned=["A text update is one copy and one paste: the link in the update file, Ctrl+C, the yellow cell on the Updates tab, Ctrl+V.",
                 "Status says whether the update is in force. If it is not used, the built-in text stays in force: all or nothing.",
                 "An update changes the wording of the rules, the cards and the start line. It never changes a formula, a page, a column or a command word.",
                 "Clearing the paste zone restores the built-in text."],
        real=["The check catches a paste that was cut off or mangled. It cannot tell a forged update from a real one: paste only an update from the source of your workbook.",
              "A rollover does not carry an update. A new template already holds the newest text.",
              "If Status reads Pasted as formulas, press Ctrl+Z and paste the update again."])

    # ------------------------------------------------------------------ short drills behind Watch and Try on reference steps
    mini = dict(book="old", books=[["old", OLD]], seed={"old": ready("2026-11-13")}, mini=True, time="", blurb="", learned=[], real=[])
    out["evening"] = dict(mini, no=0, title="Evening", view="today-morning", steps=[
        T("End of the day. Type <span class=\"say\">evening</span>.", "evening", dict(reply=[
            "<b>Today:</b> 3.1 hours. Month: 7.6 of 140. Pace: -55.4.<br><b>Not yet recorded:</b> you sent the draft reply to SAMPLE Partner A at 4:10. " + DOC +
            "<br><b>Plan</b><ol><li>Tasks T26-0002 Draft reply to counterclaim: Status Next, then Done</li><li>Tasks T26-0001: FocusDate = 2026-11-16</li></ol>Reply apply, apply 1, or no." + src("sent mail, calendar")])),
        T("One task is finished and one is lined up for Monday. Type <span class=\"say\">apply</span>.", "apply",
          dict(reply=["<b>Written.</b> T26-0002: Done, Completed 2026-11-13. T26-0001: FocusDate 2026-11-16. ChangeLog X26-0003."]), accept=["apply", "confirm"] + YES, hints=APPLY_HINTS),
        I("Evening never imports time. That is the word <b>time</b>. The picture here is the page as it stood this morning; in your workbook Today's five now changes."),
    ])
    out["friday"] = dict(mini, no=0, title="Friday", view="fileview", steps=[
        T("Friday afternoon. Type <span class=\"say\">friday</span>.", "friday", dict(reply=[
            "<b>Part 1 of 3: files.</b><ol><li>900100-0001 SAMPLE Acme v. Vendor Co.: StatusNote \"Reply to counterclaim in draft, due for filing Nov 23\" " + INF +
            " from mail this week; LastReviewed 2026-11-13</li><li>900500-0003 SAMPLE Birch v. Cedar: StatusNote unchanged; LastReviewed 2026-11-13</li><li>900400-0001 SAMPLE Oak share purchase: StatusNote unchanged; LastReviewed 2026-11-13</li></ol>"
            "Numbers &gt; Hard dates in 30 days: 8. Please compare the Key Dates page with your docket or diary.<br>Reply apply, then next." + src("mail, Teams")])),
        T("Type <span class=\"say\">apply</span>.", "apply", dict(flash=[R("fileview", "B5:M12", until("About this file", "Open tasks and dates"))],
          reply=["<b>Written.</b> Three files reviewed. ChangeLog X26-0003. Say next for part 2."]), accept=["apply", "confirm"] + YES, hints=APPLY_HINTS),
        T("On to the harvest. Type <span class=\"say\">next</span>.", "next", dict(reply=[
            "<b>Part 2 of 3: harvest.</b> One email this week reads as praise: SAMPLE Partner A, Nov 12, on the issues list. Is it a win, or praise only?<br>No training or leave found in your calendar. Say next for part 3."]),
          hints=[[r"^(apply|confirm)$", "Part 1 is written. To move on, type <span class=\"say\">next</span>."]]),
        T("Type <span class=\"say\">next</span> again for the health check.", "next", dict(reply=[
            "<b>Part 3 of 3: health.</b> Data health: All good. Every figure is 0. Two Hygiene flags: T26-0007 and T26-0010 NOT DOCKETED. Nothing to write."])),
        I("Three parts, each waiting for you. Friday is also when you compare the Key Dates page with your docket or diary."),
    ])
    out["undo"] = dict(mini, no=0, title="Undo", view="tasks-filing", steps=[
        T("The deadline was added to the wrong file. Straight away, type <span class=\"say\">undo</span>.", "undo", dict(reply=[
            "<b>Last change:</b> X26-0003, added T26-0013 File and serve response to motion, and T26-0014.<br><b>Plan</b><ol><li>" + BANG +
            " Tasks T26-0013: Status Next, then Cancelled</li><li>Tasks T26-0014: Status Next, then Cancelled</li></ol>Nothing is reversed yet. It needs <b>confirm</b>."])),
        T("A filing deadline is a (!) item, even when you are reversing it. Type <span class=\"say\">confirm</span>.", "confirm",
          dict(flash=[R("tasks-filing", "A14:L15", ("rows", "T26-0013", "T26-0014"))], reply=["<b>Reversed.</b> T26-0013 and T26-0014: Cancelled. ChangeLog X26-0004, Routine UNDO, Records X26-0003."]), hints=CONFIRM_HINTS),
        I("The rows are still there. They are never deleted: their Status now reads Cancelled in the workbook. This picture was taken before the undo."),
    ])
    out["shot"] = dict(mini, no=0, title="Time by screenshot", view="timelog", steps=[
        C("You have snipped today's entries in Intapp. Click in the Copilot message box.", ui("box"), dict(focus=True)),
        KEY(f"Paste the screenshot: press {kbd('Ctrl', 'V')}.", "ctrl+v", dict(att="Screenshot of Intapp, Fri Nov 13")),
        T("The picture is attached. Type <span class=\"say\">time</span>.", "time", dict(reply=[
            "<b>Read 1 entry for 2026-11-13.</b> The screenshot shows the day's total: 3.1.<br>TimeLog already holds one row for that day. A screenshot that shows the day's total replaces the day, so I overwrite that row in place."
            "<br><b>Plan</b><ol><li>TimeLog row 10: 2026-11-13, 900100-0001, 3.1, Draft reply to counterclaim</li></ol>TimeCheck row for 2026-11-13: Intapp 3.1, 1 entry. Reply apply."])),
        T("Type <span class=\"say\">apply</span>.", "apply", dict(flash=[R("timelog", "A10:K10", ("row", "E26-0009"))],
          reply=["<b>Written.</b> E26-0009 overwritten in place. Nothing doubled. TimeCheck 2026-11-13: <b>MATCH</b>."]), accept=["apply", "confirm"] + YES, hints=APPLY_HINTS),
        I("A report, or a screenshot that shows the day's total, replaces that day. Typed or partial entries only add rows."),
    ])
    n = 0
    for k, d in out.items():
        d["id"] = k
        if not d.get("mini"):
            n += 1
            d["no"] = n
    return out
