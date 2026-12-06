#!/usr/bin/env python3
"""Build CL 111 Practice Exam + Model Answers as a formatted .docx"""
from docx import Document
from docx.shared import Pt, Inches, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_BREAK
from docx.enum.table import WD_TABLE_ALIGNMENT

doc = Document()

# ---------- base style ----------
style = doc.styles['Normal']
style.font.name = 'Calibri'
style.font.size = Pt(11)

def center_bold(text, size=12, caps=False):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text.upper() if caps else text)
    r.bold = True
    r.font.size = Pt(size)
    return p

def heading(text, size=13, color=(31, 56, 100)):
    p = doc.add_paragraph()
    p.space_before = Pt(6)
    r = p.add_run(text)
    r.bold = True
    r.font.size = Pt(size)
    r.font.color.rgb = RGBColor(*color)
    return p

def para(text, bold=False, italic=False, indent=0):
    p = doc.add_paragraph()
    if indent:
        p.paragraph_format.left_indent = Inches(indent)
    r = p.add_run(text)
    r.bold = bold
    r.italic = italic
    return p

def qtitle(text):
    p = doc.add_paragraph()
    p.paragraph_format.space_before = Pt(10)
    r = p.add_run(text)
    r.bold = True
    return p

def numbered(text, prefix):
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.3)
    r = p.add_run(prefix + ' ' + text)
    return p

# ---------- header block ----------
center_bold('UNIVERSITY OF DAR ES SALAAM', 14)
center_bold('PRACTICE EXAMINATION — WITH MODEL ANSWERS', 12)
doc.add_paragraph()
center_bold('COLLEGE: HUMANITIES', 11)
center_bold('DEPARTMENT: CENTRE FOR COMMUNICATION STUDIES', 11)
center_bold('COURSE CODE & TITLE: CL 111 — COMMUNICATION SKILLS FOR ENGINEERS', 11)
center_bold('ACADEMIC YEAR & SEMESTER: 2021/2022, SEMESTER II', 11)
center_bold('YEAR OF STUDY: I          TIME ALLOWED: 3 HOURS', 11)
doc.add_paragraph()

heading('INSTRUCTIONS TO CANDIDATES')
instructions = [
    '1. This practice paper consists of two sections: Section A (30 marks) and Section B (30 marks).',
    '2. Answer ALL questions in Section A and Section B.',
    '3. All answers must be written clearly in the spaces provided or in your answer booklet.',
    '4. Model answers (marking guide) are provided at the end of this paper — attempt every question before checking them.',
]
for line in instructions:
    numbered(line, '')

# ---------- SECTION A ----------
heading('SECTION A (30 MARKS)', 14)

qtitle('1. Read the following extract and then, by using the outline method, make notes on five things to consider before starting a small business. (4 marks)')
extract = ('Many young people dream of owning a business after graduation. A small business can give you '
           'income and independence, but only if you plan it wisely. Here are some of the points to help you '
           'make informed decisions about the business you want to start.\n'
           'Before starting a business, you should first know what you want to offer. Check the needs of the '
           'people around you and select a product or service that meets those needs. You may also want to '
           'find out about the location of your business. Would you rather operate close to your customers or '
           'in the town centre where rent is higher? It is also best to study your competitors and find out how '
           'they serve their customers, so that you can offer something better. Last but not least, make sure '
           'you have enough capital and the right skills, because starting a business without money or '
           'knowledge can easily fail.')
p = doc.add_paragraph()
p.paragraph_format.left_indent = Inches(0.3)
p.add_run(extract).italic = True
doc.add_paragraph('Notes (outline method):')
for i in range(1, 6):
    doc.add_paragraph('\n\n\n').paragraph_format.left_indent = Inches(0.3)

qtitle('2. Prepare a reference list using the following information based on APA referencing style. (6 marks)')
refs = [
    'i)   Oxford: Oxford University Press in. Crystal, D. (2006). Language and the Internet',
    'ii)  (2018). “Noise in Organizational Communication.” Journal of Business Studies. 5, 12–30. Mwansoko, J.',
    'iii) Nairobi. 2015. East African Publishers. Business Writing Skills. Kariuki, P.',
]
for ref in refs:
    numbered(ref, '')

qtitle('3. After each statement, indicate which route of communication is being defined or discussed. Use only one word. (5 marks)')
table = doc.add_table(rows=6, cols=3)
table.style = 'Table Grid'
table.alignment = WD_TABLE_ALIGNMENT.CENTER
hdr = table.rows[0].cells
hdr[0].text = 'S/N'
hdr[1].text = 'Statement'
hdr[2].text = 'Route'
statements = [
    ('i)', 'Two senior lecturers from the Faculty of Engineering and the Faculty of Science exchange ideas on joint research during the annual research week.'),
    ('ii)', 'Workers hear that the workshop will be closed long before the management announces it officially.'),
    ('iii)', 'A notice pinned on the departmental noticeboard warns students about the examination dates.'),
    ('iv)', 'The head of laboratory reports faulty equipment directly to the Director of Works without informing the Dean of the school.'),
    ('v)', 'The Managing Director sends a memo to all branch managers informing them of the new working hours.'),
]
for idx, (sn, s) in enumerate(statements, start=1):
    row = table.rows[idx].cells
    row[0].text = sn
    row[1].text = s
    row[2].text = ''
for cell in hdr:
    for p in cell.paragraphs:
        for r in p.runs:
            r.bold = True

qtitle('4. For each of the following statements, provide an answer that best captures the explanation provided. (6 marks)')
fillins = [
    'i)    Customers at a newspaper stand moving their eyes quickly across the headlines of different newspapers were doing a type of reading called …',
    'ii)   Over the weekend, Juma reads novels around the university play field for enjoyment. Juma does a type of reading known as …',
    'iii)  In a seminar presentation, the audience follows the seminar leader’s explanation in order to understand the whole message. This type of listening is known as …',
    'iv)   The form of notes that can best capture statistical information are …',
    'v)    The ability to understand and share the feelings of another person during communication is called …',
    'vi)   A form of speech in which the speaker prepares notes in advance but delivers the talk without reading word for word, as most motivational speakers do, is called …',
    'vii)  Shaking, sweating and a squeaky voice are common symptoms, during a public presentation, of an aspect known as …',
    'viii) In a village meeting you were invited, as a learned person from the village, to say a word without any preparation. You made a type of presentation known as …',
    'ix)   A type of reading strategy highly recommended for students in higher learning institutions is abbreviated as …',
    'x)    A form of presentation used, for instance, by the Minister of Water when presenting a policy change to stakeholders is called …',
    'xi)   A discourse device that allows readers to connect what is in the text with what is in their minds so as to make correct guesses is called …',
    'xii)  Listening to a debate in order to evaluate and judge the arguments being made is known as …',
]
for f in fillins:
    numbered(f, '')

qtitle('5. Define the terms provided below, as they are used in business communication. Strictly keep to the space given. (9 marks)')
terms = ['i)  Selective listening', 'ii) Kinesics', 'iii) Feedback', 'iv) Jargon', 'v)  Paralanguage', 'vi) Memorandum']
for t in terms:
    numbered(t + '\n', '')

# ---------- SECTION B ----------
heading('SECTION B (30 MARKS)', 14)

qtitle('6. The following is a letter written by a University of Dar es Salaam student taking BSc. Mechanical Engineering, applying for an industrial training position. Identify its mistakes by rewriting it correctly using the space provided. (4 marks)')
letter_lines = [
    'Hassan Juma',
    'P.O. Box 120',
    'Dar es Salaam',
    '',
    'Hello Sir,',
    '       Manager of Swala Water Company,',
    '       P.O. Box 4520',
    '       Dar es Salaam',
    '       Tanzania',
    '',
    'Refer: industrial training position at Swala',
    '',
    'How are you sir? On my side I am okay and so is my family. I am Hassan Juma. I study at UDSM '
    'BSc. Mechanical Engineering, I am in second year. My uncle who works in your company informed me '
    'that there is a chance to apply for training. You know what, we have finished our first semester and '
    'I am just at home doing nothing. My family is poor, they don’t have money to spend on me at this time. '
    'Please, please sir help me, I am in need of the chance. I hope you will call me just after reading this '
    'letter to come and start, and I will be waiting for you.',
    '',
    'You sincere,',
    'Hassan Juma',
]
for line in letter_lines:
    if line == '':
        doc.add_paragraph()
    else:
        para(line, indent=0.3)

qtitle('7. As a student who has just finished the CL 111 course, briefly explain what a listener should do before a lecture presentation, during a lecture presentation, and after a lecture presentation, so that he/she may end up with better notes. (6 marks)')
para('a) Before the presentation\n\nb) During the presentation\n\nc) After the presentation', indent=0.3)

qtitle('8. During their seminar presentation, Group 4’s work was rejected as “a copied work”. As an academician, identify the three major errors that Group 4 made and advise them on how to avoid such errors when resubmitting the seminar presentation. (10 marks)')

qtitle('9. At the heart of public presentation, audience analysis is one of the core components. With an example for each, explain five important aspects to consider while making an audience analysis. (10 marks)')

# ---------- MODEL ANSWERS ----------
doc.add_page_break()
center_bold('MODEL ANSWERS / MARKING GUIDE', 14)
doc.add_paragraph()

heading('SECTION A')

qtitle('Question 1 — Outline notes: five things to consider before starting a small business (1 mark each)')
answers1 = [
    'A. Decide what to offer — know the product or service you want to provide.',
    'B. Market need — check the needs of the people around you (customers/demand).',
    'C. Location — choose where the business will be easy for customers to reach (near customers vs. town centre; consider rent).',
    'D. Competition — study your competitors and how they serve customers so you can offer something better.',
    'E. Capital and skills — make sure you have enough money and the right knowledge/skills to run the business.',
]
for a in answers1:
    numbered(a, '')

qtitle('Question 2 — APA reference list (2 marks each)')
answers2 = [
    'i)   Crystal, D. (2006). Language and the Internet. Oxford: Oxford University Press.',
    'ii)  Mwansoko, J. (2018). Noise in organizational communication. Journal of Business Studies, 5, 12–30.',
    'iii) Kariuki, P. (2015). Business Writing Skills. Nairobi: East African Publishers.',
]
for a in answers2:
    numbered(a, '')
para('Marking points: author’s surname and initials first; year in brackets; book/journal titles italicised (shown here by title form); place of publication before the publisher; journal article ordered as author, year, article title, journal name, volume, page numbers.', italic=True)

qtitle('Question 3 — Routes of communication (1 mark each)')
answers3 = [
    'i)   Horizontal (lateral) communication',
    'ii)  Grapevine (informal) communication',
    'iii) Written communication',
    'iv)  Diagonal (crosswise) communication',
    'v)   Downward communication',
]
for a in answers3:
    numbered(a, '')

qtitle('Question 4 — Concepts (0.5 marks each)')
answers4 = [
    'i)    Scanning',
    'ii)   Extensive reading',
    'iii)  Comprehensive (lecture) listening',
    'iv)   Tables (tabular notes)',
    'v)    Empathy',
    'vi)   Extemporaneous speech',
    'vii)  Stage fright (stage anxiety)',
    'viii) Impromptu speech',
    'ix)   SQ3R (Survey, Question, Read, Recite, Review)',
    'x)    Formal (official) oral presentation',
    'xi)   Inference',
    'xii)  Critical (evaluative) listening',
]
for a in answers4:
    numbered(a, '')

qtitle('Question 5 — Definitions (1.5 marks each)')
answers5 = [
    ('Selective listening', 'a type of listening in which the listener pays attention only to the parts of the message that interest him/her and ignores the rest.'),
    ('Kinesics', 'the study of body movements — gestures, facial expressions, eye contact and posture — used to communicate without words (non-verbal communication).'),
    ('Feedback', 'the receiver’s response to a message; it shows whether the message was understood and allows the sender to adjust or confirm.'),
    ('Jargon', 'special technical words and expressions used by members of one profession, which outsiders may not easily understand.'),
    ('Paralanguage', 'the vocal features that accompany speech — tone, pitch, volume, speed and pauses — which affect the meaning of the words without being words themselves.'),
    ('Memorandum (memo)', 'a short written message used for internal communication within an organisation, e.g. between departments.'),
]
for term, definition in answers5:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.3)
    r = p.add_run(term + ': ')
    r.bold = True
    p.add_run(definition)

heading('SECTION B')

qtitle('Question 6 — Model rewritten letter (4 marks)')
para('Marks: correct sender’s address and date (½); correct recipient’s address (½); salutation and subject/RE line (1); formal, relevant body without greetings, begging or irrelevant details (1); complimentary close, signature and full name (1).', italic=True)
model_letter = [
    ('Hassan Juma\nDepartment of Mechanical Engineering\nCollege of Engineering and Technology\nUniversity of Dar es Salaam\nP.O. Box 35131\nDar es Salaam\n6 December 2026', False),
    ('The Managing Director\nSwala Water Company Limited\nP.O. Box 4520\nDar es Salaam', False),
    ('Dear Sir/Madam,', False),
    ('RE: APPLICATION FOR AN INDUSTRIAL TRAINING POSITION', True),
    ('I am a second-year Bachelor of Science in Mechanical Engineering student at the University of Dar es '
     'Salaam. I write to apply for an industrial training position at Swala Water Company Limited during the '
     'coming vacation, as required by my degree programme.', False),
    ('During my studies I have gained knowledge in fluid mechanics, thermodynamics and engineering drawing, '
     'and I am eager to apply these skills in a practical working environment. I am hardworking, punctual and '
     'willing to learn from your experienced engineers.', False),
    ('I have enclosed my curriculum vitae and an introductory letter from the University. I am available for '
     'an interview at your convenience and can be reached through the address or telephone number above.', False),
    ('Thank you for considering my application. I look forward to your positive response.', False),
    ('Yours faithfully,\n\n\nHassan Juma', False),
]
for text, bold in model_letter:
    para(text, bold=bold, indent=0.3)

para('Mistakes in the original letter: informal greeting (“How are you sir?”); begging tone and irrelevant family details; vague reference line; missing date; wrong recipient title; no proper salutation/subject format; informal closing “You sincere” instead of “Yours faithfully”; no statement of qualifications or purpose.', italic=True)

qtitle('Question 7 — Better notes: before, during and after a lecture presentation (2 marks per part)')
answers7 = [
    ('a) Before the presentation', [
        'Preview/read the topic in advance to activate background knowledge.',
        'Identify the objectives of the lecture and note the main heading.',
        'Prepare the notebook, pens and any handouts; sit where you can see and hear well.',
    ]),
    ('b) During the presentation', [
        'Listen actively and concentrate on main ideas and supporting details.',
        'Use headings, sub-headings, abbreviations and symbols; note examples.',
        'Leave gaps for missing points; ask questions or seek clarification at the end.',
    ]),
    ('c) After the presentation', [
        'Review and revise the notes as soon as possible (within 24 hours).',
        'Fill the gaps using textbooks, handouts or friends’ notes.',
        'Summarise/rewrite the notes in your own words and store them for revision.',
    ]),
]
for part, items in answers7:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.3)
    r = p.add_run(part)
    r.bold = True
    for it in items:
        numbered(it, '•')

qtitle('Question 8 — Plagiarism: three major errors and advice (10 marks)')
para('Errors (2 marks each):', bold=True)
answers8_errors = [
    '1. Direct copying (cut-and-paste) of text from books, journals or the internet without quotation marks — verbatim copying.',
    '2. Failing to acknowledge sources — no in-text citations and no reference list for ideas, figures, tables or diagrams taken from other people.',
    '3. Presenting another person’s work as their own — e.g. submitting a friend’s or an internet paper, or “patchwriting” (paraphrasing that is still too close to the original).',
]
for e in answers8_errors:
    numbered(e, '')
para('Advice (4 marks):', bold=True)
answers8_advice = [
    '• Paraphrase properly in your own words and cite the source; use quotation marks for any exact wording.',
    '• Acknowledge all sources with correct APA in-text citations and a complete reference list.',
    '• Use your own analysis, examples and data wherever possible.',
    '• Check the work with plagiarism-detection software (e.g. Turnitin) before submission, and start the work early to avoid last-minute copying.',
]
for a in answers8_advice:
    numbered(a, '')

qtitle('Question 9 — Audience analysis: five aspects with examples (2 marks each)')
answers9 = [
    ('Demographic characteristics (age, sex, education, occupation, culture/religion): ', 'e.g. presenting a water project to villagers requires simple Swahili terms, while the same topic for engineers uses technical vocabulary.'),
    ('Level of knowledge/expertise about the topic: ', 'e.g. explaining a bridge design to fellow engineers may include formulas, but to district officials it uses drawings and cost–benefit summaries.'),
    ('Size of the audience: ', 'e.g. a committee of ten allows discussion and handouts, while 500 students in a hall require a microphone, projector and large fonts.'),
    ('Attitude/interest of the audience (supportive, neutral or hostile): ', 'e.g. convincing sceptical villagers about a relocation plan requires showing benefits and answering their objections.'),
    ('Expectations and needs of the audience: ', 'e.g. investors expect costs and expected profits, while students expect practical guidance and worked examples.'),
]
for lead, ex in answers9:
    p = doc.add_paragraph()
    p.paragraph_format.left_indent = Inches(0.3)
    r = p.add_run(lead)
    r.bold = True
    p.add_run(ex)
para('Other acceptable aspects: environment/venue and time of presentation; language proficiency; cultural background.', italic=True)

doc.save('CL111_Practice_Exam_and_Model_Answers.docx')
print('Saved CL111_Practice_Exam_and_Model_Answers.docx')
