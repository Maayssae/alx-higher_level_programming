from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
from pptx.dml.color import RGBColor

def create_mobbing_presentation():
    prs = Presentation()
    prs.slide_width = Inches(10)
    prs.slide_height = Inches(7.5)

    # Slide 1: Title Slide
    slide = prs.slides.add_slide(prs.slide_layouts[6])

    # Add colorful background
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(41, 128, 185)  # Blue

    # Title
    title_box = slide.shapes.add_textbox(Inches(1), Inches(2.5), Inches(8), Inches(1))
    title_frame = title_box.text_frame
    title_frame.text = "MOB PROGRAMMING"
    title_para = title_frame.paragraphs[0]
    title_para.alignment = PP_ALIGN.CENTER
    title_para.font.size = Pt(54)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(255, 255, 255)

    # Subtitle
    subtitle_box = slide.shapes.add_textbox(Inches(1), Inches(3.7), Inches(8), Inches(0.8))
    subtitle_frame = subtitle_box.text_frame
    subtitle_frame.text = "All the brilliant minds working together!"
    subtitle_para = subtitle_frame.paragraphs[0]
    subtitle_para.alignment = PP_ALIGN.CENTER
    subtitle_para.font.size = Pt(28)
    subtitle_para.font.italic = True
    subtitle_para.font.color.rgb = RGBColor(236, 240, 241)

    # Emoji/icon representation
    emoji_box = slide.shapes.add_textbox(Inches(4), Inches(5), Inches(2), Inches(0.6))
    emoji_frame = emoji_box.text_frame
    emoji_frame.text = "👥 💻 🚀"
    emoji_para = emoji_frame.paragraphs[0]
    emoji_para.alignment = PP_ALIGN.CENTER
    emoji_para.font.size = Pt(48)

    # Slide 2: Agenda
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(236, 240, 241)

    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.7))
    title_frame = title_box.text_frame
    title_frame.text = "📋 Today's Journey"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(40)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(41, 128, 185)

    content_box = slide.shapes.add_textbox(Inches(1.5), Inches(1.5), Inches(7), Inches(5))
    tf = content_box.text_frame

    agenda_items = [
        "1. What is Mob Programming? 🤔",
        "2. How Does It Work? ⚙️",
        "3. Benefits & Challenges 📊",
        "4. INTERACTIVE ACTIVITY: Try It Out! 🎮",
        "5. Real-World Success Stories 🎬",
        "6. Best Practices 💡",
        "7. QUIZ TIME! 🏆"
    ]

    for item in agenda_items:
        p = tf.add_paragraph()
        p.text = item
        p.font.size = Pt(24)
        p.space_before = Pt(10)
        p.font.color.rgb = RGBColor(44, 62, 80)
        if "INTERACTIVE" in item or "QUIZ" in item:
            p.font.bold = True
            p.font.color.rgb = RGBColor(231, 76, 60)

    # Slide 3: What is Mob Programming?
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(255, 255, 255)

    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.7))
    title_frame = title_box.text_frame
    title_frame.text = "What is Mob Programming? 🤔"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(36)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(41, 128, 185)

    content_box = slide.shapes.add_textbox(Inches(1), Inches(1.5), Inches(8), Inches(5.5))
    tf = content_box.text_frame

    p = tf.paragraphs[0]
    p.text = "Definition:"
    p.font.size = Pt(28)
    p.font.bold = True
    p.font.color.rgb = RGBColor(231, 76, 60)

    definition = tf.add_paragraph()
    definition.text = '"All the brilliant minds working on the same thing, at the same time, in the same space, and at the same computer."'
    definition.font.size = Pt(22)
    definition.font.italic = True
    definition.space_before = Pt(15)
    definition.font.color.rgb = RGBColor(52, 73, 94)

    p2 = tf.add_paragraph()
    p2.text = "\nKey Concept:"
    p2.font.size = Pt(28)
    p2.font.bold = True
    p2.space_before = Pt(20)
    p2.font.color.rgb = RGBColor(231, 76, 60)

    concept = tf.add_paragraph()
    concept.text = "• Whole team works together on one task\n• One driver (keyboard), multiple navigators (ideas)\n• Rotate roles every 10-15 minutes"
    concept.font.size = Pt(20)
    concept.space_before = Pt(10)
    concept.font.color.rgb = RGBColor(52, 73, 94)

    # Slide 4: How Does It Work?
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(46, 204, 113)

    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.4), Inches(9), Inches(0.7))
    title_frame = title_box.text_frame
    title_frame.text = "How Does It Work? ⚙️"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(36)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(255, 255, 255)

    content_box = slide.shapes.add_textbox(Inches(0.8), Inches(1.3), Inches(8.5), Inches(5.7))
    tf = content_box.text_frame

    roles = [
        ("👨‍💻 DRIVER", "• Has the keyboard\n• Implements the ideas\n• Focuses on typing only", RGBColor(255, 255, 255)),
        ("🧭 NAVIGATORS", "• Provide direction & ideas\n• Think strategically\n• Review and discuss", RGBColor(255, 255, 255)),
        ("🔄 ROTATION", "• Every 10-15 minutes\n• Everyone gets a turn\n• Keeps energy high", RGBColor(255, 255, 255))
    ]

    for role_title, role_desc, color in roles:
        p = tf.add_paragraph()
        p.text = role_title
        p.font.size = Pt(26)
        p.font.bold = True
        p.space_before = Pt(15)
        p.font.color.rgb = color

        p2 = tf.add_paragraph()
        p2.text = role_desc
        p2.font.size = Pt(18)
        p2.space_before = Pt(5)
        p2.font.color.rgb = RGBColor(236, 240, 241)

    # Slide 5: Benefits
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(255, 255, 255)

    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.4), Inches(9), Inches(0.7))
    title_frame = title_box.text_frame
    title_frame.text = "Benefits of Mob Programming 📊"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(36)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(46, 204, 113)

    content_box = slide.shapes.add_textbox(Inches(1), Inches(1.3), Inches(8), Inches(5.7))
    tf = content_box.text_frame

    benefits = [
        "✅ Higher Code Quality - Multiple eyes catch bugs early",
        "✅ Knowledge Sharing - Everyone learns from each other",
        "✅ Fewer Blockers - Team solves problems together",
        "✅ Better Communication - Constant collaboration",
        "✅ Collective Ownership - No single point of failure",
        "✅ Faster Onboarding - New members learn quickly",
        "✅ Reduced Context Switching - Deep focus on one task"
    ]

    for benefit in benefits:
        p = tf.add_paragraph()
        p.text = benefit
        p.font.size = Pt(20)
        p.space_before = Pt(12)
        p.font.color.rgb = RGBColor(44, 62, 80)

    # Slide 6: Challenges
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(255, 255, 255)

    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.4), Inches(9), Inches(0.7))
    title_frame = title_box.text_frame
    title_frame.text = "Challenges & Solutions 🔧"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(36)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(231, 76, 60)

    content_box = slide.shapes.add_textbox(Inches(0.8), Inches(1.3), Inches(8.5), Inches(5.7))
    tf = content_box.text_frame

    challenges = [
        ("⚠️ Challenge: Seems expensive (multiple people on one task)",
         "✓ Solution: Fewer bugs = less rework, faster delivery"),
        ("⚠️ Challenge: Potential for dominant personalities",
         "✓ Solution: Set clear rotation rules & encourage all voices"),
        ("⚠️ Challenge: Can be mentally exhausting",
         "✓ Solution: Take regular breaks, rotate frequently"),
        ("⚠️ Challenge: Not suitable for all tasks",
         "✓ Solution: Use for complex problems, not simple tasks")
    ]

    for challenge, solution in challenges:
        p = tf.add_paragraph()
        p.text = challenge
        p.font.size = Pt(18)
        p.font.bold = True
        p.space_before = Pt(12)
        p.font.color.rgb = RGBColor(192, 57, 43)

        p2 = tf.add_paragraph()
        p2.text = solution
        p2.font.size = Pt(16)
        p2.space_before = Pt(5)
        p2.font.color.rgb = RGBColor(39, 174, 96)

    # Slide 7: INTERACTIVE ACTIVITY - Instructions
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(155, 89, 182)

    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    title_frame.text = "🎮 INTERACTIVE ACTIVITY TIME!"
    title_para = title_frame.paragraphs[0]
    title_para.alignment = PP_ALIGN.CENTER
    title_para.font.size = Pt(40)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(255, 255, 255)

    content_box = slide.shapes.add_textbox(Inches(1), Inches(1.5), Inches(8), Inches(5.5))
    tf = content_box.text_frame

    p = tf.paragraphs[0]
    p.text = "Let's Experience Mob Programming!"
    p.font.size = Pt(28)
    p.font.bold = True
    p.font.color.rgb = RGBColor(255, 255, 255)
    p.alignment = PP_ALIGN.CENTER

    activity = tf.add_paragraph()
    activity.text = "\nActivity: Build a Paper Tower"
    activity.font.size = Pt(24)
    activity.font.bold = True
    activity.space_before = Pt(20)
    activity.font.color.rgb = RGBColor(255, 235, 59)

    rules = [
        "1. Form groups of 4-5 people",
        "2. One person is the 'Driver' (builds with hands)",
        "3. Others are 'Navigators' (give instructions)",
        "4. Goal: Build the tallest tower in 5 minutes",
        "5. Rotate driver every 60 seconds",
        "6. Driver can ONLY follow navigator instructions!"
    ]

    for rule in rules:
        p = tf.add_paragraph()
        p.text = rule
        p.font.size = Pt(18)
        p.space_before = Pt(8)
        p.font.color.rgb = RGBColor(255, 255, 255)

    # Slide 8: Activity Debrief
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(52, 152, 219)

    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.7))
    title_frame = title_box.text_frame
    title_frame.text = "Activity Debrief: What Did We Learn? 💭"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(34)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(255, 255, 255)

    content_box = slide.shapes.add_textbox(Inches(1), Inches(1.4), Inches(8), Inches(5.6))
    tf = content_box.text_frame

    p = tf.paragraphs[0]
    p.text = "Discussion Questions:"
    p.font.size = Pt(26)
    p.font.bold = True
    p.font.color.rgb = RGBColor(255, 235, 59)

    questions = [
        "• How did it feel to be the driver?",
        "• How did it feel to be a navigator?",
        "• Was communication clear?",
        "• Did rotating help or hurt?",
        "• How is this like/unlike coding together?",
        "• What made collaboration effective or difficult?"
    ]

    for q in questions:
        p = tf.add_paragraph()
        p.text = q
        p.font.size = Pt(22)
        p.space_before = Pt(15)
        p.font.color.rgb = RGBColor(255, 255, 255)

    # Slide 9: Video Section
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(44, 62, 80)

    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(0.7))
    title_frame = title_box.text_frame
    title_frame.text = "🎬 Real-World Mob Programming"
    title_para = title_frame.paragraphs[0]
    title_para.alignment = PP_ALIGN.CENTER
    title_para.font.size = Pt(36)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(255, 255, 255)

    # Video placeholder
    video_box = slide.shapes.add_textbox(Inches(2), Inches(2), Inches(6), Inches(3))
    video_frame = video_box.text_frame
    video_frame.vertical_anchor = MSO_ANCHOR.MIDDLE

    p = video_frame.paragraphs[0]
    p.text = "📺\n\nVIDEO PLACEHOLDER"
    p.alignment = PP_ALIGN.CENTER
    p.font.size = Pt(32)
    p.font.bold = True
    p.font.color.rgb = RGBColor(255, 255, 255)

    link_box = slide.shapes.add_textbox(Inches(1.5), Inches(5.5), Inches(7), Inches(1))
    link_frame = link_box.text_frame
    p = link_frame.paragraphs[0]
    p.text = "Recommended Video:\n'Mob Programming' by Woody Zuill (YouTube)\nOR 'A day of Mob Programming' by Woody Zuill"
    p.alignment = PP_ALIGN.CENTER
    p.font.size = Pt(16)
    p.font.color.rgb = RGBColor(236, 240, 241)

    note_box = slide.shapes.add_textbox(Inches(1), Inches(6.5), Inches(8), Inches(0.7))
    note_frame = note_box.text_frame
    p = note_frame.paragraphs[0]
    p.text = "💡 During presentation: Play 2-3 minute clip showing a real mob programming session"
    p.alignment = PP_ALIGN.CENTER
    p.font.size = Pt(14)
    p.font.italic = True
    p.font.color.rgb = RGBColor(255, 235, 59)

    # Slide 10: Success Stories
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(255, 255, 255)

    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.4), Inches(9), Inches(0.7))
    title_frame = title_box.text_frame
    title_frame.text = "Success Stories 🏆"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(36)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(230, 126, 34)

    content_box = slide.shapes.add_textbox(Inches(0.8), Inches(1.3), Inches(8.5), Inches(5.7))
    tf = content_box.text_frame

    stories = [
        ("🏢 Hunter Industries", "Pioneered mob programming since 2011. Reported dramatic improvements in quality and team morale."),
        ("💼 Cucumber Ltd", "Uses mobbing for complex feature development. Reduced bugs by 40% and improved time-to-market."),
        ("🚀 Spotify Teams", "Several teams use mob programming for critical infrastructure work. Faster knowledge transfer across teams."),
        ("🎓 Education Sector", "Universities teaching mob programming report students learn collaboration skills alongside coding.")
    ]

    for company, story in stories:
        p = tf.add_paragraph()
        p.text = company
        p.font.size = Pt(22)
        p.font.bold = True
        p.space_before = Pt(15)
        p.font.color.rgb = RGBColor(41, 128, 185)

        p2 = tf.add_paragraph()
        p2.text = story
        p2.font.size = Pt(16)
        p2.space_before = Pt(5)
        p2.font.color.rgb = RGBColor(52, 73, 94)

    # Slide 11: Best Practices
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(26, 188, 156)

    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.4), Inches(9), Inches(0.7))
    title_frame = title_box.text_frame
    title_frame.text = "Best Practices for Successful Mobbing 💡"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(34)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(255, 255, 255)

    content_box = slide.shapes.add_textbox(Inches(0.8), Inches(1.3), Inches(8.5), Inches(5.7))
    tf = content_box.text_frame

    practices = [
        "⏰ Set clear time limits for rotation (10-15 min)",
        "🎯 Choose appropriate tasks (complex > simple)",
        "☕ Take regular breaks (5 min every hour)",
        "🤝 Create a safe environment - all ideas welcome",
        "📱 Minimize distractions - phones away!",
        "🗣️ Encourage everyone to contribute",
        "📊 Use a big screen everyone can see",
        "📝 Document decisions as you go",
        "🔄 Retrospect regularly - what's working?"
    ]

    for practice in practices:
        p = tf.add_paragraph()
        p.text = practice
        p.font.size = Pt(20)
        p.space_before = Pt(10)
        p.font.color.rgb = RGBColor(255, 255, 255)

    # Slide 12: When to Use Mobbing
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(255, 255, 255)

    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.4), Inches(9), Inches(0.7))
    title_frame = title_box.text_frame
    title_frame.text = "When to Use Mob Programming? 🤔"
    title_para = title_frame.paragraphs[0]
    title_para.font.size = Pt(36)
    title_para.font.bold = True
    title_para.font.color.rgb = RGBColor(41, 128, 185)

    # Left column - GOOD FOR
    good_box = slide.shapes.add_textbox(Inches(0.5), Inches(1.4), Inches(4.5), Inches(5.5))
    tf_good = good_box.text_frame

    p = tf_good.paragraphs[0]
    p.text = "✅ GREAT FOR:"
    p.font.size = Pt(26)
    p.font.bold = True
    p.font.color.rgb = RGBColor(46, 204, 113)

    good_items = [
        "Complex problem solving",
        "Critical features",
        "Learning new technology",
        "Onboarding new members",
        "Architecture decisions",
        "Bug hunting",
        "Code reviews"
    ]

    for item in good_items:
        p = tf_good.add_paragraph()
        p.text = f"• {item}"
        p.font.size = Pt(18)
        p.space_before = Pt(8)
        p.font.color.rgb = RGBColor(39, 174, 96)

    # Right column - NOT GOOD FOR
    not_good_box = slide.shapes.add_textbox(Inches(5.5), Inches(1.4), Inches(4), Inches(5.5))
    tf_not = not_good_box.text_frame

    p = tf_not.paragraphs[0]
    p.text = "❌ NOT IDEAL FOR:"
    p.font.size = Pt(26)
    p.font.bold = True
    p.font.color.rgb = RGBColor(231, 76, 60)

    not_items = [
        "Simple, routine tasks",
        "Individual research",
        "Writing documentation",
        "Administrative work",
        "Personal experiments",
        "Well-defined solo work"
    ]

    for item in not_items:
        p = tf_not.add_paragraph()
        p.text = f"• {item}"
        p.font.size = Pt(18)
        p.space_before = Pt(8)
        p.font.color.rgb = RGBColor(192, 57, 43)

    # Slide 13: QUIZ - Introduction
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(142, 68, 173)

    title_box = slide.shapes.add_textbox(Inches(1), Inches(2.5), Inches(8), Inches(1.5))
    title_frame = title_box.text_frame
    title_frame.vertical_anchor = MSO_ANCHOR.MIDDLE

    p = title_frame.paragraphs[0]
    p.text = "🏆 QUIZ TIME! 🏆"
    p.alignment = PP_ALIGN.CENTER
    p.font.size = Pt(56)
    p.font.bold = True
    p.font.color.rgb = RGBColor(255, 255, 255)

    subtitle_box = slide.shapes.add_textbox(Inches(1), Inches(4.5), Inches(8), Inches(1))
    subtitle_frame = subtitle_box.text_frame
    p = subtitle_frame.paragraphs[0]
    p.text = "Let's test your knowledge!"
    p.alignment = PP_ALIGN.CENTER
    p.font.size = Pt(32)
    p.font.italic = True
    p.font.color.rgb = RGBColor(255, 235, 59)

    # Slide 14: Quiz Question 1
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(255, 255, 255)

    q_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(1.2))
    q_frame = q_box.text_frame
    p = q_frame.paragraphs[0]
    p.text = "Question 1: How often should you rotate the driver role?"
    p.font.size = Pt(28)
    p.font.bold = True
    p.font.color.rgb = RGBColor(142, 68, 173)

    options_box = slide.shapes.add_textbox(Inches(1.5), Inches(2.5), Inches(7), Inches(4))
    tf = options_box.text_frame

    options = [
        "A) Every 30-60 minutes",
        "B) Every 10-15 minutes",
        "C) Once per day",
        "D) Only when someone asks"
    ]

    for i, option in enumerate(options):
        p = tf.add_paragraph() if i > 0 else tf.paragraphs[0]
        p.text = option
        p.font.size = Pt(26)
        p.space_before = Pt(20)
        p.font.color.rgb = RGBColor(44, 62, 80)
        if "B)" in option:
            p.font.bold = True

    # Slide 15: Quiz Question 2
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(255, 255, 255)

    q_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(1.2))
    q_frame = q_box.text_frame
    p = q_frame.paragraphs[0]
    p.text = "Question 2: What is the driver's main responsibility?"
    p.font.size = Pt(28)
    p.font.bold = True
    p.font.color.rgb = RGBColor(142, 68, 173)

    options_box = slide.shapes.add_textbox(Inches(1.5), Inches(2.5), Inches(7), Inches(4))
    tf = options_box.text_frame

    options = [
        "A) Make all the decisions",
        "B) Type what the navigators suggest",
        "C) Work independently",
        "D) Review other people's code"
    ]

    for i, option in enumerate(options):
        p = tf.add_paragraph() if i > 0 else tf.paragraphs[0]
        p.text = option
        p.font.size = Pt(26)
        p.space_before = Pt(20)
        p.font.color.rgb = RGBColor(44, 62, 80)
        if "B)" in option:
            p.font.bold = True

    # Slide 16: Quiz Question 3
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(255, 255, 255)

    q_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(1.2))
    q_frame = q_box.text_frame
    p = q_frame.paragraphs[0]
    p.text = "Question 3: What is a key benefit of mob programming?"
    p.font.size = Pt(28)
    p.font.bold = True
    p.font.color.rgb = RGBColor(142, 68, 173)

    options_box = slide.shapes.add_textbox(Inches(1), Inches(2.5), Inches(8), Inches(4))
    tf = options_box.text_frame

    options = [
        "A) Faster individual work",
        "B) Less communication needed",
        "C) Knowledge sharing across team",
        "D) Everyone can work on different tasks"
    ]

    for i, option in enumerate(options):
        p = tf.add_paragraph() if i > 0 else tf.paragraphs[0]
        p.text = option
        p.font.size = Pt(26)
        p.space_before = Pt(20)
        p.font.color.rgb = RGBColor(44, 62, 80)
        if "C)" in option:
            p.font.bold = True

    # Slide 17: Quiz Question 4
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(255, 255, 255)

    q_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.5), Inches(9), Inches(1.2))
    q_frame = q_box.text_frame
    p = q_frame.paragraphs[0]
    p.text = "Question 4: Mob programming works best for:"
    p.font.size = Pt(28)
    p.font.bold = True
    p.font.color.rgb = RGBColor(142, 68, 173)

    options_box = slide.shapes.add_textbox(Inches(1), Inches(2.5), Inches(8), Inches(4))
    tf = options_box.text_frame

    options = [
        "A) Simple, repetitive tasks",
        "B) Complex problems requiring collaboration",
        "C) Individual research tasks",
        "D) Writing personal notes"
    ]

    for i, option in enumerate(options):
        p = tf.add_paragraph() if i > 0 else tf.paragraphs[0]
        p.text = option
        p.font.size = Pt(26)
        p.space_before = Pt(20)
        p.font.color.rgb = RGBColor(44, 62, 80)
        if "B)" in option:
            p.font.bold = True

    # Slide 18: Quiz Results
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(46, 204, 113)

    title_box = slide.shapes.add_textbox(Inches(1), Inches(1.5), Inches(8), Inches(1))
    title_frame = title_box.text_frame
    p = title_frame.paragraphs[0]
    p.text = "Quiz Answers 📝"
    p.alignment = PP_ALIGN.CENTER
    p.font.size = Pt(44)
    p.font.bold = True
    p.font.color.rgb = RGBColor(255, 255, 255)

    answers_box = slide.shapes.add_textbox(Inches(1.5), Inches(3), Inches(7), Inches(3.5))
    tf = answers_box.text_frame

    answers = [
        "1. B) Every 10-15 minutes ✓",
        "2. B) Type what navigators suggest ✓",
        "3. C) Knowledge sharing across team ✓",
        "4. B) Complex problems requiring collaboration ✓"
    ]

    for answer in answers:
        p = tf.add_paragraph() if answers.index(answer) > 0 else tf.paragraphs[0]
        p.text = answer
        p.font.size = Pt(26)
        p.space_before = Pt(15)
        p.font.color.rgb = RGBColor(255, 255, 255)
        p.font.bold = True

    # Slide 19: Key Takeaways
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(41, 128, 185)

    title_box = slide.shapes.add_textbox(Inches(0.5), Inches(0.4), Inches(9), Inches(0.8))
    title_frame = title_box.text_frame
    p = title_frame.paragraphs[0]
    p.text = "Key Takeaways 🎯"
    p.font.size = Pt(40)
    p.font.bold = True
    p.font.color.rgb = RGBColor(255, 255, 255)

    content_box = slide.shapes.add_textbox(Inches(1), Inches(1.5), Inches(8), Inches(5.5))
    tf = content_box.text_frame

    takeaways = [
        "🎯 Mob programming = whole team working together",
        "🔄 Regular rotation keeps everyone engaged",
        "💡 Knowledge sharing is a superpower",
        "🏆 Best for complex, high-value problems",
        "🤝 Communication & collaboration are key",
        "⚡ Try it with your next challenging task!"
    ]

    for takeaway in takeaways:
        p = tf.add_paragraph() if takeaways.index(takeaway) > 0 else tf.paragraphs[0]
        p.text = takeaway
        p.font.size = Pt(28)
        p.space_before = Pt(18)
        p.font.color.rgb = RGBColor(255, 255, 255)

    # Slide 20: Thank You / Q&A
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    background = slide.background
    fill = background.fill
    fill.solid()
    fill.fore_color.rgb = RGBColor(52, 73, 94)

    title_box = slide.shapes.add_textbox(Inches(1), Inches(2), Inches(8), Inches(1.5))
    title_frame = title_box.text_frame
    p = title_frame.paragraphs[0]
    p.text = "Thank You!"
    p.alignment = PP_ALIGN.CENTER
    p.font.size = Pt(56)
    p.font.bold = True
    p.font.color.rgb = RGBColor(255, 255, 255)

    qa_box = slide.shapes.add_textbox(Inches(1), Inches(4), Inches(8), Inches(1))
    qa_frame = qa_box.text_frame
    p = qa_frame.paragraphs[0]
    p.text = "Questions? 🙋"
    p.alignment = PP_ALIGN.CENTER
    p.font.size = Pt(40)
    p.font.color.rgb = RGBColor(255, 235, 59)

    emoji_box = slide.shapes.add_textbox(Inches(3), Inches(5.5), Inches(4), Inches(1))
    emoji_frame = emoji_box.text_frame
    p = emoji_frame.paragraphs[0]
    p.text = "👥 💻 🚀"
    p.alignment = PP_ALIGN.CENTER
    p.font.size = Pt(48)

    # Save presentation
    prs.save('/vercel/sandbox/Mob_Programming_Interactive_Presentation.pptx')
    print("✅ Presentation created successfully!")
    print("📊 Total slides: 20")
    print("📁 File: Mob_Programming_Interactive_Presentation.pptx")

if __name__ == "__main__":
    create_mobbing_presentation()
