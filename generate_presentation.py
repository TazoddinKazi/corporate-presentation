"""
#!/usr/bin/env python3
"""

from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor

slides = [
    {
        "title": "Proactive Momentum: Leading with Purpose",
        "subtitle": "Build. Lead. Execute.",
        "notes": (
            "Good morning. Today we focus on the power of being proactive — on building momentum before "
            "problems become crises. Over the next six slides we’ll travel through core concepts that keep "
            "successful teams ahead of change: teamwork, leadership, planning, execution, measurement, and action. "
            "I want you to leave with one clear takeaway: proactively shaping outcomes is a repeatable skill, not luck.\n\n"
            "Start by picturing your team as a well-tuned engine. When parts communicate and anticipate needs, "
            "performance rises and stress falls. That’s the difference between reacting to events and leading them.\n\n"
            "In this session I’ll share short, practical ideas you can apply immediately — quick wins that create capacity, "
            "and longer-term practices that shift culture. Think: clearer roles, predictable cadence, and regular checkpoints that prevent surprises.\n\n"
            "As we move through each topic, consider one area you can change this week. Keep that in mind; at the end we’ll convert that idea into a small, measurable step. For now, let’s begin with teamwork — the multiplier that turns leadership intent into results."
        ),
        "image_hint": "Unsplash: teamwork / meeting (https://unsplash.com/s/photos/teamwork)"
    },
    {
        "title": "Teamwork: The Multiplier Effect",
        "subtitle": "Together we achieve more — intentionally.",
        "bullets": ["Clear roles", "Shared ownership", "Communication rhythm"],
        "notes": (
            "Teamwork isn’t just being together — it’s working together with clarity. The first pillar is role clarity: "
            "everyone must know their deliverables and how they feed into the whole. Ambiguity kills speed and morale.\n\n"
            "Second, shared ownership. Shift from \"my task\" to \"our outcome.\" When people own outcomes rather than tasks, "
            "they anticipate each other, cover gaps, and reduce rework.\n\n"
            "Third, establish a communication rhythm: daily check-ins for short coordination, weekly reviews for priorities, "
            "and monthly retrospectives for learning. These cadences are simple but incredibly effective: they create a predictable environment where issues surface early and solutions happen fast.\n\n"
            "Practical step: pick one routine to standardize this week — a 15-minute daily standup or a weekly priorities email. Make it brief, consistent, and outcome-focused."
        ),
        "image_hint": "Unsplash: team huddle (https://unsplash.com/photos/HkTMcmlMOUQ)"
    },
    {
        "title": "Leadership: Direction with Empathy",
        "subtitle": "Lead to enable — clarity + care.",
        "bullets": ["Vision clarity", "Empowerment", "Coaching mindset"],
        "notes": (
            "Leadership is less about authority and more about enabling others to operate at their best. First, be a beacon: "
            "clear, concise vision aligns decisions. If people know the destination, they will choose appropriate routes.\n\n"
            "Second, empower your team. Remove obstacles and give people autonomy to act within guardrails. Empowerment accelerates decisions and builds accountability.\n\n"
            "Third, adopt a coaching mindset. Great leaders ask questions that guide discovery rather than prescribing solutions. Coaching builds capability — and capability scales.\n\n"
            "Actionable move: in your next one-on-one, ask two coaching questions: \"What’s one obstacle you want solved?\" and \"What outcome would success look like?\" Use those answers to unblock and enable, not to take over."
        ),
        "image_hint": "Unsplash: leadership / compass (https://unsplash.com/s/photos/leadership)"
    },
    {
        "title": "Planning: Intentional Roadmaps, Not To-Do Lists",
        "subtitle": "Plan the path so you can accelerate execution.",
        "bullets": ["Prioritize outcomes", "Time-boxed milestones", "Contingency thinking"],
        "notes": (
            "Planning should be lightweight yet intentional. The aim is to prioritize outcomes, not tasks. Begin by asking: "
            \"Which deliverable moves the needle most?\" Let that guide your plan.\n\n"
            "Adopt time-boxed milestones. Instead of open-ended activities, set short, measurable checkpoints. This prevents scope creep and makes progress visible.\n\n"
            "Finally, think contingently. Identify one plausible risk per milestone and designate a simple mitigation. Contingency thinking turns surprises into manageable events.\n\n"
            "For a practical start: create a 30–60–90 day roadmap that lists the top 3 outcomes for each window, with single owners and one risk per outcome."
        ),
        "image_hint": "Pexels: roadmap / strategy (https://www.pexels.com/search/roadmap/)"
    },
    {
        "title": "Execute & Measure: Speed with Signal",
        "subtitle": "What gets measured gets improved.",
        "bullets": ["Focused KPIs", "Fast feedback loops", "Continuous improvement"],
        "notes": (
            "Execution without measurement is guesswork. Choose a small set of KPIs — ideally 1 to 3 — that clearly relate to your top outcomes. These should be leading indicators where possible.\n\n"
            "Build fast feedback loops: short experiments, collect results, and iterate. That reduces risk while accelerating learning. Use simple dashboards or even a shared status board so visibility is continuous, not episodic.\n\n"
            "Encourage a culture of continuous improvement: celebrate wins and extract lessons from setbacks.\n\n"
            "Quick win: pick one KPI to track this week and set a 7-day experiment to move it. Report results at next sync and decide whether to scale, pivot, or stop."
        ),
        "image_hint": "Unsplash: analytics / dashboard (https://unsplash.com/s/photos/analytics)"
    },
    {
        "title": "Take the First Step — Be Proactive Today",
        "subtitle": "Small actions compound into lasting momentum.",
        "bullets": ["Standardize one rhythm", "Run one 7-day experiment", "Share one outcome publicly"],
        "notes": (
            "To close, I’ll give you three simple actions you can take immediately to make a proactive shift. First, standardize one rhythm — "
            "a daily check-in or a weekly priorities sync. Make it non-negotiable and brief.\n\n"
            "Second, run one 7-day experiment aimed at a top priority. Keep it small, measurable, and time-boxed.\n\n"
            "Third, share one outcome publicly — at a team meeting or in your update stream. Visibility creates momentum and accountability.\n\n"
            "Remember: proactive work doesn’t require extra hours — it requires focused choices. If you commit to these three steps this week, you will create forward motion that compounds."
        ),
        "image_hint": "Unsplash: action / launch (https://unsplash.com/s/photos/action)"
    }
]

prs = Presentation()
prs.slide_width = Inches(13.333333)
prs.slide_height = Inches(7.5)

blue_primary = RGBColor(10, 102, 194)
white = RGBColor(255, 255, 255)

def add_title_slide(prs, title, subtitle, notes, hint):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    band = slide.shapes.add_textbox(Inches(0), Inches(0), prs.slide_width, Inches(0.7))
    band.fill.solid()
    band.fill.fore_color.rgb = blue_primary
    tbox = slide.shapes.add_textbox(Inches(0.6), Inches(1.4), prs.slide_width - Inches(1.2), Inches(2.0))
    tf = tbox.text_frame
    p = tf.paragraphs[0]
    p.text = title
    p.font.size = Pt(40)
    p.font.bold = True
    p.font.color.rgb = blue_primary
    sbox = slide.shapes.add_textbox(Inches(0.6), Inches(3.0), prs.slide_width - Inches(1.2), Inches(0.8))
    stf = sbox.text_frame
    sp = stf.paragraphs[0]
    sp.text = subtitle
    sp.font.size = Pt(18)
    stf.paragraphs[0].font.color.rgb = RGBColor(60,60,60)
    ibox = slide.shapes.add_textbox(Inches(8.6), Inches(1.4), Inches(4.0), Inches(3.0))
    ibox.text_frame.text = "Image placeholder\\n" + hint
    slide.notes_slide.notes_text_frame.text = notes

def add_content_slide(prs, title, subtitle, bullets, notes, hint):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    title_box = slide.shapes.add_textbox(Inches(0.4), Inches(0.3), Inches(12.4), Inches(0.6))
    title_box.text_frame.text = title
    title_box.text_frame.paragraphs[0].font.size = Pt(28)
    title_box.text_frame.paragraphs[0].font.bold = True
    title_box.text_frame.paragraphs[0].font.color.rgb = blue_primary
    sub = slide.shapes.add_textbox(Inches(0.4), Inches(1.0), Inches(7.5), Inches(0.7))
    sub.text_frame.text = subtitle
    sub.text_frame.paragraphs[0].font.size = Pt(16)
    b = slide.shapes.add_textbox(Inches(0.4), Inches(1.8), Inches(7.5), Inches(4.0))
    tf = b.text_frame
    if bullets:
        tf.clear()
        for i, bullet in enumerate(bullets):
            p = tf.add_paragraph() if i>0 else tf.paragraphs[0]
            p.text = "• " + bullet
            p.font.size = Pt(18)
            p.font.color.rgb = RGBColor(50,50,50)
    ibox = slide.shapes.add_textbox(Inches(8.2), Inches(1.8), Inches(4.7), Inches(3.6))
    ibox.text_frame.text = "Image / Icon placeholder\\n" + hint
    slide.notes_slide.notes_text_frame.text = notes


add_title_slide(prs, slides[0]["title"], slides[0]["subtitle"], slides[0]["notes"], slides[0]["image_hint"])
for s in slides[1:]:
    add_content_slide(prs, s["title"], s["subtitle"], s.get("bullets"), s["notes"], s["image_hint"])

out_fn = "corporate-presentation.pptx"
prs.save(out_fn)
print(f"Saved {out_fn}")