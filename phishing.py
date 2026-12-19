from pptx import Presentation
from pptx.util import Inches, Pt
from pptx.dml.color import RGBColor

# Initialize Widescreen 16:9 Presentation
prs = Presentation()
prs.slide_width = Inches(13.333)
prs.slide_height = Inches(7.5)

# Cyber Security Color Palette (Dark Navy, Cyan Accent, Light Text)
BG_COLOR = RGBColor(15, 23, 42)        # Deep Slate Navy
CARD_COLOR = RGBColor(30, 41, 59)      # Dark Card Background
ACCENT_COLOR = RGBColor(56, 189, 248)  # Cyber Cyan
ALERT_COLOR = RGBColor(248, 113, 113)  # Soft Red for Warnings
TEXT_COLOR = RGBColor(241, 245, 249)   # Crisp White-Gray
MUTED_COLOR = RGBColor(148, 163, 184)  # Muted Gray

def set_slide_bg(slide):
    bg = slide.background
    fill = bg.fill
    fill.solid()
    fill.fore_color.rgb = BG_COLOR

def add_footer(slide, slide_num):
    footer = slide.shapes.add_textbox(Inches(0.6), Inches(6.95), Inches(12.1), Inches(0.4))
    tf = footer.text_frame
    p = tf.paragraphs[0]
    p.text = f"CodeAlpha Cyber Security Internship  |  Phishing Awareness Training  |  MD MOHAIMINUL ISLAM      Slide {slide_num}"
    p.font.size = Pt(12)
    p.font.color.rgb = MUTED_COLOR

def add_content_slide(title_text, subtitle_text, bullets, slide_num, is_warning=False):
    slide = prs.slides.add_slide(prs.slide_layouts[6])
    set_slide_bg(slide)

    # Top Accent Bar
    bar = slide.shapes.add_shape(1, Inches(0.6), Inches(0.45), Inches(0.12), Inches(0.75))
    bar.fill.solid()
    bar.fill.fore_color.rgb = ALERT_COLOR if is_warning else ACCENT_COLOR
    bar.line.fill.background()

    # Title
    title_box = slide.shapes.add_textbox(Inches(0.85), Inches(0.38), Inches(11.8), Inches(0.6))
    tf = title_box.text_frame
    p = tf.paragraphs[0]
    p.text = title_text
    p.font.size = Pt(30)
    p.font.bold = True
    p.font.color.rgb = TEXT_COLOR

    # Subtitle
    sub_box = slide.shapes.add_textbox(Inches(0.85), Inches(0.92), Inches(11.8), Inches(0.4))
    tf_sub = sub_box.text_frame
    p_sub = tf_sub.paragraphs[0]
    p_sub.text = subtitle_text
    p_sub.font.size = Pt(16)
    p_sub.font.color.rgb = ALERT_COLOR if is_warning else ACCENT_COLOR

    # Content Card Box
    card = slide.shapes.add_shape(1, Inches(0.6), Inches(1.55), Inches(12.13), Inches(5.15))
    card.fill.solid()
    card.fill.fore_color.rgb = CARD_COLOR
    card.line.color.rgb = RGBColor(51, 65, 85)

    # Bullet Points
    content_box = slide.shapes.add_textbox(Inches(0.9), Inches(1.75), Inches(11.5), Inches(4.8))
    tf_c = content_box.text_frame
    tf_c.word_wrap = True

    for idx, (heading, desc) in enumerate(bullets):
        p = tf_c.paragraphs[0] if idx == 0 else tf_c.add_paragraph()
        p.space_after = Pt(14)

        run_head = p.add_run()
        run_head.text = f"▸ {heading}: "
        run_head.font.size = Pt(18)
        run_head.font.bold = True
        run_head.font.color.rgb = ALERT_COLOR if is_warning else ACCENT_COLOR

        run_desc = p.add_run()
        run_desc.text = desc
        run_desc.font.size = Pt(17)
        run_desc.font.color.rgb = TEXT_COLOR

    add_footer(slide, slide_num)

# --- SLIDE 1: TITLE SLIDE ---
s1 = prs.slides.add_slide(prs.slide_layouts[6])
set_slide_bg(s1)

accent_line = s1.shapes.add_shape(1, Inches(1.0), Inches(2.1), Inches(1.5), Inches(0.08))
accent_line.fill.solid()
accent_line.fill.fore_color.rgb = ACCENT_COLOR
accent_line.line.fill.background()

t_box = s1.shapes.add_textbox(Inches(1.0), Inches(2.35), Inches(11.3), Inches(1.6))
tf1 = t_box.text_frame
tf1.word_wrap = True
p1 = tf1.paragraphs[0]
p1.text = "Phishing Awareness Training"
p1.font.size = Pt(48)
p1.font.bold = True
p1.font.color.rgb = TEXT_COLOR

p2 = tf1.add_paragraph()
p2.text = "Spot, Stop & Report Social Engineering Attacks"
p2.font.size = Pt(24)
p2.font.color.rgb = ACCENT_COLOR
p2.space_before = Pt(10)

meta_box = s1.shapes.add_textbox(Inches(1.0), Inches(4.5), Inches(11.3), Inches(1.2))
tf_m = meta_box.text_frame
pm = tf_m.paragraphs[0]
pm.text = "Prepared by: MD MOHAIMINUL ISLAM  |  Cyber Security Intern at CodeAlpha"
pm.font.size = Pt(18)
pm.font.color.rgb = MUTED_COLOR

# --- SLIDE 2 ---
add_content_slide(
    "1. What is Phishing?",
    "Understanding the Most Common Cyber Threat",
    [
        ("Definition", "A social engineering cyberattack where attackers disguise themselves as trusted organizations (banks, tech giants, or colleagues)."),
        ("Primary Objective", "Trick victims into revealing sensitive credentials (passwords, OTPs, credit card details) or installing malicious software."),
        ("Why It Works", "Targets human psychology—fear, urgency, curiosity, and trust—rather than technical system vulnerabilities."),
        ("Global Impact", "Over 90% of successful organizational data breaches begin with a deceptive phishing message.")
    ], 2
)

# --- SLIDE 3 ---
add_content_slide(
    "2. Major Types of Phishing Attacks",
    "Different Channels and Targeting Methods Used by Attackers",
    [
        ("Bulk Email Phishing", "Mass-scale emails sent to millions pretending to be PayPal, Netflix, or banks to harvest login credentials."),
        ("Spear Phishing", "Highly targeted attacks aimed at a specific individual or company using researched personal details (OSINT)."),
        ("Whaling", "Spear phishing directed specifically at high-profile targets like CEOs, CFOs, or government officials."),
        ("Smishing (SMS Phishing)", "Deceptive text messages claiming package delivery failures or mobile banking blocks with malicious links."),
        ("Vishing (Voice Phishing)", "Phone calls using Caller ID spoofing where attackers pose as IT support or bank officers to extract OTPs.")
    ], 3
)

# --- SLIDE 4 ---
add_content_slide(
    "3. How Phishing Works (Attack Lifecycle)",
    "Step-by-Step Anatomy of a Phishing Campaign",
    [
        ("Step 1 - Reconnaissance", "Attackers gather target email lists, phone numbers, and employee details from data leaks and social media."),
        ("Step 2 - Weaponization", "Setting up lookalike domains (typosquatting), cloning legitimate login pages, or embedding malware in files."),
        ("Step 3 - Delivery", "Sending urgent emails, SMS messages, or making spoofed calls designed to bypass spam filters."),
        ("Step 4 - Exploitation", "The victim clicks the link, enters credentials on the fake portal, or opens an infected attachment."),
        ("Step 5 - Account Takeover", "Attackers steal funds, access corporate networks, or deploy ransomware using the compromised credentials.")
    ], 4
)

# --- SLIDE 5 ---
add_content_slide(
    "4. Social Engineering Manipulation Tactics",
    "How Attackers Hack the Human Mind",
    [
        ("Artificial Urgency", "'Your account will be permanently suspended in 2 hours!' — forces victims to act before thinking."),
        ("Fear & Intimidation", "Fake legal notices, tax warnings, or unauthorized login alerts to trigger panic."),
        ("Greed & Rewards", "Too-good-to-be-true offers like lottery wins, free gift cards, or fake job offers."),
        ("Authority & Trust", "Impersonating the CEO, HR department, or IT Helpdesk requesting immediate action.")
    ], 5, is_warning=True
)

# --- SLIDE 6 ---
add_content_slide(
    "5. How to Spot a Phishing Email (Red Flags)",
    "Key Warning Signs Every User Must Check",
    [
        ("Mismatched Sender Domain", "Display name says 'Microsoft Support', but actual email is 'alert@micros0ft-verify.com'."),
        ("Generic Greetings", "Uses impersonal openings like 'Dear Valued Customer' instead of your registered name."),
        ("Suspicious Hyperlinks", "Hovering over a button reveals a completely unrelated or shortened URL (e.g., bit.ly, tinyurl)."),
        ("Dangerous Attachments", "Unexpected .zip, .exe, .iso, or macro-enabled Word/Excel files (.docm, .xlsm)."),
        ("Poor Grammar & Formatting", "Unusual phrasing, spelling mistakes, or low-resolution company logos.")
    ], 6, is_warning=True
)

# --- SLIDE 7 ---
add_content_slide(
    "6. Real-World Example: Fake vs. Legitimate",
    "Analyzing a Deceptive Security Alert",
    [
        ("Fake Sender", "security-team@g00gle-account-alert.com (Notice the zeros '00' instead of 'oo')."),
        ("Subject Line", "URGENT: Unknown device logged in from Russia! Secure your account NOW."),
        ("Malicious Call-to-Action", "Button links to 'http://g00gle-login-check.xyz' instead of 'google.com'."),
        ("Key Takeaway", "Legitimate companies never ask for passwords or OTPs via email links or threaten instant deletion.")
    ], 7
)

# --- SLIDE 8 ---
add_content_slide(
    "7. Inspecting Fake Websites & The HTTPS Myth",
    "Why a Padlock Icon Does Not Guarantee Safety",
    [
        ("The HTTPS Misconception", "HTTPS (padlock icon) only means traffic is encrypted—cybercriminals also use free SSL certificates on phishing sites!"),
        ("Typosquatting Domains", "Check every character carefully: 'amaz0n.com', 'paypa1.com', or 'faceb00k.com'."),
        ("Subdomain Tricks", "In 'paypal.com.security-update.net', the real domain is 'security-update.net', NOT PayPal."),
        ("Safe Habit", "Always type the official website address manually or use saved browser bookmarks.")
    ], 8
)

# --- SLIDE 9 ---
add_content_slide(
    "8. Best Practices to Protect Yourself",
    "Proactive Defense Against Phishing Attacks",
    [
        ("Enable Multi-Factor Authentication (MFA)", "Use Authenticator apps or hardware keys; even if your password leaks, MFA blocks hackers."),
        ("Use a Password Manager", "Password managers verify the exact domain and will NOT auto-fill credentials on fake lookalike sites."),
        ("Verify Out-of-Band", "If an email or call claims to be from your bank or boss, call them back using an official number."),
        ("Keep Systems Updated", "Regularly update browsers, OS, and antivirus tools to block malicious payloads.")
    ], 9
)

# --- SLIDE 10 ---
add_content_slide(
    "9. Incident Response: What If You Clicked?",
    "Immediate Steps to Minimize Damage",
    [
        ("Step 1 - Disconnect Immediately", "Unplug Ethernet or turn off Wi-Fi to stop malware from communicating with the attacker's server."),
        ("Step 2 - Change Passwords", "Using a separate, clean device, immediately change passwords for the affected account and any reused accounts."),
        ("Step 3 - Revoke Active Sessions", "Log out of all active devices in account security settings and enable 2FA/MFA."),
        ("Step 4 - Report the Incident", "Notify your organization's IT Security team or your bank's fraud department right away.")
    ], 10, is_warning=True
)

# --- SLIDE 11 ---
add_content_slide(
    "10. Quick Knowledge Check (Quiz)",
    "Test Your Phishing Detection Skills",
    [
        ("Q1 - Suspicious Attachment", "HR sends an unexpected 'Bonus_List.xlsm' asking you to click 'Enable Macros'. Safe or Phishing? -> PHISHING!"),
        ("Q2 - The Padlock Icon", "A login page has 'https://' and a green padlock. Does this mean the site is 100% genuine? -> NO!"),
        ("Q3 - Urgent OTP Call", "Someone claiming to be from your bank asks for your SMS OTP to cancel a fraud charge. Action? -> HANG UP!"),
        ("Q4 - Strongest Defense", "Which security feature stops attackers even if they steal your password? -> Multi-Factor Authentication (MFA).")
    ], 11
)

output_file = "Phishing_Awareness_Training.pptx"
prs.save(output_file)
print(f"[+] Successfully generated: {output_file}")
