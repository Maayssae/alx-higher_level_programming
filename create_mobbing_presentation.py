from pptx import Presentation
from pptx.util import Inches, Pt


def add_title_slide(prs, title, subtitle=None, notes=None):
    slide = prs.slides.add_slide(prs.slide_layouts[0])
    slide.shapes.title.text = title
    if subtitle:
        subtitle_placeholder = slide.placeholders[1]
        subtitle_placeholder.text = subtitle
    if notes:
        slide.notes_slide.notes_text_frame.text = notes


def add_bullet_slide(prs, title, bullets, notes=None):
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = title
    body_shape = slide.shapes.placeholders[1]
    tf = body_shape.text_frame
    tf.clear()
    for idx, bullet in enumerate(bullets):
        if idx == 0:
            p = tf.paragraphs[0]
        else:
            p = tf.add_paragraph()
        if isinstance(bullet, tuple):
            text, level = bullet
            p.level = level
        else:
            text = bullet
        p.text = text
    if notes:
        slide.notes_slide.notes_text_frame.text = notes


def add_two_column_slide(prs, title, left_title, left_points, right_title, right_points, notes=None):
    slide = prs.slides.add_slide(prs.slide_layouts[3])
    slide.shapes.title.text = title
    left_frame = slide.shapes.placeholders[1].text_frame
    left_frame.clear()
    left_frame.text = left_title
    for point in left_points:
        p = left_frame.add_paragraph()
        if isinstance(point, tuple):
            text, level = point
            p.level = level
        else:
            text = point
        p.text = text
    right_frame = slide.shapes.placeholders[2].text_frame
    right_frame.clear()
    right_frame.text = right_title
    for point in right_points:
        p = right_frame.add_paragraph()
        if isinstance(point, tuple):
            text, level = point
            p.level = level
        else:
            text = point
        p.text = text
    if notes:
        slide.notes_slide.notes_text_frame.text = notes


def add_video_slide(prs, title, description, video_url, prompts, notes=None):
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = title
    body_shape = slide.shapes.placeholders[1]
    tf = body_shape.text_frame
    tf.clear()
    p = tf.paragraphs[0]
    p.text = description
    p.font.bold = True
    link_paragraph = tf.add_paragraph()
    link_paragraph.text = "Video link: "
    run = link_paragraph.add_run()
    run.text = video_url
    run.hyperlink.address = video_url
    for prompt in prompts:
        p = tf.add_paragraph()
        p.text = prompt
        p.level = 1
    if notes:
        slide.notes_slide.notes_text_frame.text = notes


def add_quiz_slide(prs, title, questions, notes=None):
    slide = prs.slides.add_slide(prs.slide_layouts[1])
    slide.shapes.title.text = title
    body_shape = slide.shapes.placeholders[1]
    tf = body_shape.text_frame
    tf.clear()
    for idx, q in enumerate(questions, start=1):
        question_text = q["question"]
        options = q.get("options", [])
        answer = q.get("answer")
        p = tf.add_paragraph()
        p.text = f"Q{idx}. {question_text}"
        p.level = 0
        for letter, option in options:
            opt_paragraph = tf.add_paragraph()
            opt_paragraph.text = f"{letter}. {option}"
            opt_paragraph.level = 1
        if answer:
            ans_paragraph = tf.add_paragraph()
            ans_paragraph.text = f"Debrief: {answer}"
            ans_paragraph.level = 2
    if notes:
        slide.notes_slide.notes_text_frame.text = notes


def build_presentation():
    prs = Presentation()

    add_title_slide(
        prs,
        title="Understanding Workplace Mobbing",
        subtitle="Interactive strategies to recognize and stop group bullying",
        notes="Welcome everyone. Aim for a curious, supportive tone."
    )

    add_bullet_slide(
        prs,
        title="Session Roadmap (20–25 min)",
        bullets=[
            "Hook: quick pulse check",
            "What mobbing looks like and why it matters",
            "Impact on people and teams",
            "Spotting risks and red flags",
            "Strategies, policies, and culture shifts",
            "Interactive cases, video, and mini-quiz"
        ],
        notes="Preview the flow so learners know what to expect."
    )

    add_bullet_slide(
        prs,
        title="Interactive Hook: Pulse Check (3 min)",
        bullets=[
            "Scan QR/poll link or raise hands for each prompt",
            "Prompt 1: Have you witnessed group pressure that felt unfair?",
            "Prompt 2: How confident are you in intervening? 1 (low) – 5 (high)",
            "Capture 2–3 voices to surface expectations for the session"
        ],
        notes="Use Mentimeter, Slido, or a quick hand-raise. Normalize mixed experiences."
    )

    add_bullet_slide(
        prs,
        title="What is Workplace Mobbing?",
        bullets=[
            "Sustained, collective harassment directed at one employee",
            "Involves repeated acts aimed at isolating or expelling the target",
            "Differs from bullying: multiple actors, often tacit managerial approval",
            "Also called group bullying, workplace gang-up, or co-worker harassment"
        ],
        notes="Clarify terminology and emphasize intentional, repeated nature."
    )

    add_bullet_slide(
        prs,
        title="How Mobbing Unfolds",
        bullets=[
            "Trigger: conflict, difference, or perceived threat sparks criticism",
            "Escalation: rumors, exclusion, and impossible demands stack up",
            "Institutionalization: complaints ignored, HR processes weaponized",
            "Outcome: resignation, dismissal, or long-term health fallout"
        ],
        notes="Walk through a narrative timeline so learners can visualize the pattern."
    )

    add_bullet_slide(
        prs,
        title="Signals & Behaviors",
        bullets=[
            "Public humiliation, sarcasm, or relentless teasing",
            "Information withholding, meeting ambushes, or goalpost shifting",
            "Social freezing: silent treatment, exclusion from informal networks",
            "Micro-aggressions that accumulate into a hostile climate"
        ],
        notes="Invite participants to add signals they've observed."
    )

    add_two_column_slide(
        prs,
        title="Impact Snapshot",
        left_title="On Individuals",
        left_points=[
            "Anxiety, burnout, PTSD-like symptoms",
            "Sleep disruption, hypertension, chronic pain",
            "Career derailment and financial strain",
            "Isolation from support networks"
        ],
        right_title="On Teams & Orgs",
        right_points=[
            "Lower productivity and engagement",
            "Higher absenteeism and turnover costs",
            "Innovation freeze and knowledge loss",
            "Legal exposure and reputational damage"
        ],
        notes="Underline that mobbing is not just a 'personal problem'."
    )

    add_bullet_slide(
        prs,
        title="Data Points",
        bullets=[
            "EU OSHA reports ~14% of workers witness mobbing behaviors annually",
            "Targets often take 2+ years to recover full confidence",
            "Estimated cost of workplace bullying in UK: £18B/year (CIPD)",
            "Under-reporting remains high due to fear of retaliation"
        ],
        notes="Source credible studies and note that numbers vary by country."
    )

    add_bullet_slide(
        prs,
        title="Roles in the System",
        bullets=[
            "Instigators: launch attacks and set the tone",
            "Joiners: follow the instigator to signal belonging",
            "Passive bystanders: avoid involvement but allow harm",
            "Allies/upstanders: disrupt the pattern and support the target"
        ],
        notes="Encourage participants to reflect on their own default role."
    )

    add_bullet_slide(
        prs,
        title="Why Mobbing Takes Hold",
        bullets=[
            "High-stress environments that normalize aggression",
            "Power imbalances and unclear decision paths",
            "Leaders who reward competition over collaboration",
            "Bias against those who are 'different' or new"
        ],
        notes="Bridge into prevention: address root causes, not just symptoms."
    )

    add_two_column_slide(
        prs,
        title="Red Flags to Watch",
        left_title="Team Climate",
        left_points=[
            "Meetings where one person is consistently shut down",
            "Jokes that punch down and go unchecked",
            "Whisper networks deciding assignments",
            "Escalating complaints dismissed as 'personality clashes'"
        ],
        right_title="Process Clues",
        right_points=[
            "Performance goals suddenly unattainable",
            "HR processes weaponized to document the target",
            "Unexplained removal from projects or email lists",
            "Surge in anonymous feedback about one individual"
        ],
        notes="Invite the class to flag additional clues they've seen."
    )

    add_bullet_slide(
        prs,
        title="Case Vignette: Lina",
        bullets=[
            "Lina joins as a senior analyst with new ideas",
            "Manager feels threatened and starts copy-pasting her work without credit",
            "Peers stop inviting Lina to prep calls; she hears rumors about being 'difficult'",
            "HR dismisses her complaint as a 'misunderstanding'"
        ],
        notes="Set up the interactive group task. Keep narration tight."
    )

    add_bullet_slide(
        prs,
        title="Interactive: Map the Mobbing (6 min)",
        bullets=[
            "Form trios. Chart Lina's timeline on sticky notes or virtual board",
            "Identify actors: instigator, joiners, bystanders, potential allies",
            "Mark key escalation points and missed intervention moments",
            "Share 1 insight per group back to the room"
        ],
        notes="Monitor time. Prompt quieter voices to contribute."
    )

    add_video_slide(
        prs,
        title="Video: Recognizing Group Bullying",
        description="Play the 3:28 clip to visualize warning signs in action.",
        video_url="https://www.youtube.com/watch?v=6EWqS2gvNBI",
        prompts=[
            "While watching: note behaviors that escalate the harm",
            "After viewing: pair-share one tactic you saw that could have stopped it"
        ],
        notes="Have the video cued up. Debrief immediately to reinforce learning."
    )

    add_bullet_slide(
        prs,
        title="Rights & Policies",
        bullets=[
            "Many jurisdictions classify mobbing under harassment or psychological injury laws",
            "EU: Framework Agreement on Harassment and Violence at Work (2007)",
            "US: Healthy Workplace Bill (state-level efforts) and OSHA duty of care",
            "Document incidents, seek support, and leverage whistleblower protections"
        ],
        notes="Remind participants to check country- or company-specific policies."
    )

    add_two_column_slide(
        prs,
        title="Intervention Tactics",
        left_title="Individual Playbook",
        left_points=[
            "Log incidents factually with dates and witnesses",
            "Set boundaries: use 'I' statements and request clarity",
            "Recruit allies and mentors early",
            "Access employee assistance or counseling"
        ],
        right_title="Leader & HR Playbook",
        right_points=[
            "Respond quickly to reports; avoid neutrality",
            "Audit workload and incentive structures",
            "Train managers on trauma-informed conversations",
            "Track patterns through exit interviews and surveys"
        ],
        notes="Highlight collaboration between individuals and systems."
    )

    add_bullet_slide(
        prs,
        title="Culture Builders",
        bullets=[
            "Define zero-tolerance expectations in onboarding",
            "Reward constructive dissent and psychological safety",
            "Use regular retrospectives to surface conflict early",
            "Celebrate allyship stories to reinforce norms"
        ],
        notes="Tie back to organizational values and leadership modeling."
    )

    add_bullet_slide(
        prs,
        title="Interactive: Design a 3-Step Action Plan (5 min)",
        bullets=[
            "Teams choose: prevention, intervention, or recovery focus",
            "Draft three concrete actions your workplace could adopt",
            "Assign owners and timeline for each action",
            "Gallery walk or chat flood: capture standout ideas"
        ],
        notes="Encourage specificity. Capture ideas in shared doc or whiteboard."
    )

    add_quiz_slide(
        prs,
        title="Knowledge Check: Rapid Quiz",
        questions=[
            {
                "question": "Which scenario best fits mobbing?",
                "options": [
                    ("A", "One manager repeatedly berates a direct report privately"),
                    ("B", "Several colleagues coordinate to isolate and discredit a peer"),
                    ("C", "Two teammates disagree during a project meeting"),
                    ("D", "A new hire requests feedback from the team")
                ],
                "answer": "B — group action, coordinated, sustained."
            },
            {
                "question": "First supportive response as a bystander?",
                "options": [
                    ("A", "Tell the target to toughen up"),
                    ("B", "Spread the rumor to stay informed"),
                    ("C", "Check in privately and offer to document"),
                    ("D", "Avoid involvement to stay neutral")
                ],
                "answer": "C — validates the target and gathers evidence."
            },
            {
                "question": "Quality documentation includes…",
                "options": [
                    ("A", "Feelings only"),
                    ("B", "Dates, quotes, witnesses, impact"),
                    ("C", "Anonymous complaints"),
                    ("D", "HR gossip")
                ],
                "answer": "B — specific facts strengthen the case."
            }
        ],
        notes="Have participants answer via Kahoot, poll, or colored cards."
    )

    add_bullet_slide(
        prs,
        title="Reflection & Commitments",
        bullets=[
            "1 minute silent reflection: Where can you influence change?",
            "Share one micro-action in the chat or on sticky notes",
            "Pair up to hold each other accountable next month"
        ],
        notes="End on empowerment. Offer follow-up resources or office hours."
    )

    add_bullet_slide(
        prs,
        title="Further Resources",
        bullets=[
            "Workplace Bullying Institute — research and toolkits",
            "EU OSHA: Preventing Workplace Harassment guidance",
            "Amy Edmondson: The Fearless Organization (book)",
            "Psychological Safety podcast episodes on bystander courage"
        ],
        notes="Encourage continuous learning and support networks."
    )

    add_bullet_slide(
        prs,
        title="Questions & Support",
        bullets=[
            "Thank you for leaning into a tough topic",
            "Contact: [insert facilitator email / HR contact]",
            "Office hours next week for deeper dives"
        ],
        notes="Invite final questions. Offer to stay after for confidential chats."
    )

    prs.save("interactive_mobbing_presentation.pptx")


if __name__ == "__main__":
    build_presentation()
