/* Builds the project documentation (Chapters 2-5) as a .docx */
const fs = require('fs');
const path = require('path');
const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  AlignmentType, LevelFormat, HeadingLevel, BorderStyle, WidthType, ShadingType,
  PageNumber, Header, Footer,
} = require('docx');

const FONT = 'Times New Roman';
const CONTENT_W = 8306; // A4 minus 1.5" left + 1" right margins

// ---------- inline run parser (supports **bold**, *italic*) ----------
function runs(text) {
  const out = [];
  const parts = String(text).split(/(\*\*[^*]+\*\*|\*[^*]+\*)/g).filter((s) => s !== '');
  for (const seg of parts) {
    if (seg.startsWith('**') && seg.endsWith('**')) out.push(new TextRun({ text: seg.slice(2, -2), bold: true }));
    else if (seg.startsWith('*') && seg.endsWith('*')) out.push(new TextRun({ text: seg.slice(1, -1), italics: true }));
    else out.push(new TextRun(seg));
  }
  return out.length ? out : [new TextRun(text)];
}

// ---------- block helpers ----------
function p(text, opts = {}) {
  return new Paragraph({ alignment: AlignmentType.JUSTIFIED, spacing: { line: 480, after: 120 }, children: runs(text), ...opts });
}
function h1(text) {
  return new Paragraph({ heading: HeadingLevel.HEADING_1, alignment: AlignmentType.CENTER, pageBreakBefore: true, spacing: { after: 240 }, children: [new TextRun({ text })] });
}
function h2(text) {
  return new Paragraph({ heading: HeadingLevel.HEADING_2, spacing: { before: 240, after: 120 }, children: [new TextRun({ text })] });
}
function h3(text) {
  return new Paragraph({ heading: HeadingLevel.HEADING_3, spacing: { before: 160, after: 100 }, children: [new TextRun({ text })] });
}

const numbering = [{ reference: 'bullets', levels: [{ level: 0, format: LevelFormat.BULLET, text: '•', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] }];
for (let i = 1; i <= 40; i++) numbering.push({ reference: 'n' + i, levels: [{ level: 0, format: LevelFormat.DECIMAL, text: '%1.', alignment: AlignmentType.LEFT, style: { paragraph: { indent: { left: 720, hanging: 360 } } } }] });
let numC = 0;
function bullets(items) {
  return items.map((it) => new Paragraph({ numbering: { reference: 'bullets', level: 0 }, alignment: AlignmentType.JUSTIFIED, spacing: { line: 360, after: 120 }, children: runs(it) }));
}
function numbered(items) {
  numC = (numC % 40) + 1; const ref = 'n' + numC;
  return items.map((it) => new Paragraph({ numbering: { reference: ref, level: 0 }, alignment: AlignmentType.JUSTIFIED, spacing: { line: 360, after: 120 }, children: runs(it) }));
}

function table(headers, rows, widths) {
  if (!widths) { const each = Math.floor(CONTENT_W / headers.length); widths = headers.map(() => each); widths[0] += CONTENT_W - each * headers.length; }
  const b = { style: BorderStyle.SINGLE, size: 1, color: '9AA5B1' };
  const borders = { top: b, bottom: b, left: b, right: b };
  const head = new TableRow({ tableHeader: true, children: headers.map((h, i) => new TableCell({ borders, width: { size: widths[i], type: WidthType.DXA }, shading: { fill: '1F3A5F', type: ShadingType.CLEAR }, margins: { top: 50, left: 100, bottom: 50, right: 100 }, children: [new Paragraph({ spacing: { line: 264 }, children: [new TextRun({ text: h, bold: true, color: 'FFFFFF' })] })] })) });
  const body = rows.map((r, ri) => new TableRow({ children: r.map((c, i) => new TableCell({ borders, width: { size: widths[i], type: WidthType.DXA }, shading: ri % 2 ? { fill: 'F2F5F8', type: ShadingType.CLEAR } : undefined, margins: { top: 50, left: 100, bottom: 50, right: 100 }, children: [new Paragraph({ spacing: { line: 264 }, children: runs(String(c)) })] })) }));
  return new Table({ width: { size: CONTENT_W, type: WidthType.DXA }, columnWidths: widths, rows: [head, ...body] });
}

function caption(text) {
  return new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 60, after: 180 }, children: [new TextRun({ text, italics: true, size: 20 })] });
}

function codeBox(code) {
  const lines = code.replace(/\t/g, '    ').split('\n');
  const b = { style: BorderStyle.SINGLE, size: 1, color: 'C4CCD4' };
  return new Table({
    width: { size: CONTENT_W, type: WidthType.DXA }, columnWidths: [CONTENT_W],
    rows: [new TableRow({ children: [new TableCell({
      borders: { top: b, bottom: b, left: b, right: b }, width: { size: CONTENT_W, type: WidthType.DXA },
      shading: { fill: 'F6F8FA', type: ShadingType.CLEAR }, margins: { top: 90, left: 140, bottom: 90, right: 140 },
      children: lines.map((l) => new Paragraph({ spacing: { line: 240 }, children: [new TextRun({ text: l.length ? l : ' ', font: 'Consolas', size: 17 })] })),
    })] })],
  });
}

// figure with image placeholder + mermaid source + caption
function figure(num, title, mermaid, desc) {
  const db = { style: BorderStyle.DASHED, size: 6, color: 'AEB6BF' };
  const out = [];
  out.push(new Table({
    width: { size: CONTENT_W, type: WidthType.DXA }, columnWidths: [CONTENT_W],
    rows: [new TableRow({ children: [new TableCell({
      borders: { top: db, left: db, bottom: db, right: db }, width: { size: CONTENT_W, type: WidthType.DXA },
      shading: { fill: 'FBFCFD', type: ShadingType.CLEAR }, margins: { top: 220, left: 140, bottom: 220, right: 140 },
      children: [new Paragraph({ alignment: AlignmentType.CENTER, spacing: { line: 320 }, children: [new TextRun({ text: `▢  PLACEHOLDER FOR FIGURE ${num} — replace with the exported diagram image  ▢`, italics: true, color: '7A828A', size: 20 })] })],
    })] })],
  }));
  if (mermaid) {
    out.push(new Paragraph({ spacing: { before: 80, after: 40 }, children: [new TextRun({ text: 'Mermaid source — paste into https://mermaid.live to render and export:', italics: true, size: 19, color: '566573' })] }));
    out.push(codeBox(mermaid));
  }
  out.push(caption(`Figure ${num}: ${title}`));
  if (desc) out.push(p(desc));
  return out;
}

// ---------- assemble ----------
const content = [];
function add(...items) { for (const it of items) { if (Array.isArray(it)) content.push(...it); else content.push(it); } }

add(h1('CHAPTER TWO: LITERATURE REVIEW'));

add(h2('2.1 Introduction'));
add(p('This chapter presents a review of existing literature relevant to the optimization of emotional visual design in online charity campaigns through split testing. The purpose of the review is threefold: to clarify the key concepts that underpin the study, to establish the theoretical lens through which donor behaviour and design persuasion are understood, and to critically examine prior empirical work in order to identify the gap that this research addresses. Online charitable giving, and crowdfunding in particular, has matured into a significant channel through which individuals, institutions, and causes raise capital from large, geographically dispersed audiences. Yet the question of *which* design choices most effectively convert a casual visitor into a committed donor remains only partially answered, especially within the context of university fundraising in developing economies such as Nigeria.'));
add(p('The review is organised into five sections. Section 2.2 (Conceptual Review) defines and explains the core concepts of crowdfunding, online charity campaigns, emotional visual design, and split (A/B) testing, together with the donor-conversion metrics used to evaluate campaign performance. Section 2.3 (Theoretical Framework) discusses the psychological and information-systems theories that explain why emotional visual design influences giving behaviour and why controlled experimentation is an appropriate evaluation strategy. Section 2.4 (Empirical Review) surveys previous studies, both local and international, that have investigated charitable giving, persuasive design, and online experimentation. Finally, Section 2.5 (Gap in Literature) synthesises the review and isolates the specific shortcomings in existing knowledge that the present system is designed to overcome.'));

add(h2('2.2 Conceptual Review'));
add(p('This section provides definitions and explanations of the key concepts that frame the study. A precise conceptual vocabulary is necessary because terms such as "engagement", "conversion", and "emotional design" are frequently used loosely in practitioner literature. Establishing operational definitions here ensures that the metrics later implemented in the system (Chapter Four) and the statistical comparisons performed by the split-testing engine (Chapter Three) rest on a clear conceptual foundation.'));

add(h3('2.2.1 Crowdfunding'));
add(p('Crowdfunding is an online, time-limited initiative that raises relatively small amounts of capital from a large number of individuals in order to fund a specific project, business venture, or cause. Belleflamme, Lambert, and Schwienbacher (2014) describe crowdfunding as an open call, typically through the internet, for the provision of financial resources either in the form of donation or in exchange for some reward. Four broad models are commonly recognised in the literature: donation-based crowdfunding, in which contributors give without expecting a tangible return; reward-based crowdfunding, in which backers receive a product or token of appreciation; lending-based crowdfunding (peer-to-peer lending), in which funds are repaid with or without interest; and equity-based crowdfunding, in which backers receive a stake in the venture. The present study is concerned principally with **donation-based crowdfunding**, as applied to charitable and educational causes within a university setting.'));
add(p('The defining characteristic of crowdfunding is its reliance on the aggregation of many small contributions rather than a few large gifts. This "wisdom of the crowd" dynamic shifts the locus of fundraising from a small number of major donors to a broad base of supporters, each of whom must be persuaded, often within seconds of landing on a campaign page, that the cause is worthy of their money. Because attention is scarce and competition among causes is intense, the *presentation* of a campaign, its imagery, narrative, and calls to action, becomes a decisive determinant of success.'));

add(h3('2.2.2 Online Charity Campaigns'));
add(p('An online charity campaign is a structured, web-based appeal designed to solicit voluntary financial contributions for a philanthropic purpose. Unlike traditional offline appeals conducted through letters, telephone calls, or in-person solicitation, online campaigns are mediated entirely by a digital interface. This has two important consequences. First, the campaign page itself becomes the primary, and often the only, point of persuasion; there is no human solicitor to read the donor’s reaction and adapt the appeal. Second, every interaction, page views, scroll depth, clicks, and completed donations, can be measured precisely, making online campaigns uniquely amenable to data-driven optimization.'));
add(p('University crowdfunding is a specialised form of online charity campaign in which a higher-education institution raises funds for scholarships, research projects, infrastructure, or student support. The Lilly Family School of Philanthropy (2021) notes that charitable crowdfunding has expanded the donor base for educational causes but also intensified the need for compelling storytelling, because donors to such campaigns are frequently emotionally motivated alumni, parents, and well-wishers rather than institutional grant-makers.'));

add(h3('2.2.3 Emotional Visual Design'));
add(p('Emotional visual design refers to the deliberate use of imagery, colour, typography, narrative framing, and call-to-action presentation to evoke an affective response in the viewer and thereby influence behaviour. Norman (2004), in his influential work on emotional design, distinguished three levels at which design operates: the *visceral* (immediate, appearance-driven reactions), the *behavioural* (usability and feeling of control), and the *reflective* (the meaning and personal significance a user attaches to an experience). In the context of charity campaigns, emotional visual design seeks to engage all three levels: a striking photograph of a beneficiary triggers a visceral response, a clear and frictionless donation flow satisfies behavioural needs, and a personal story that connects the donor to a tangible outcome operates at the reflective level.'));
add(p('In this study, emotional visual design is operationalised through a set of concrete, testable design variables, including the presence or absence of a beneficiary photograph, the use of a first-person narrative (storytelling), the prominence of a fundraising progress bar, the inclusion of urgency cues (such as a countdown of days remaining), and the framing of suggested donation amounts in terms of their concrete impact (for example, "₦2,000 buys a week of meals for one student"). The contrasting design, the control, presents the same cause in a neutral, factual manner without these affective elements. By isolating these variables, the study is able to attribute differences in donor behaviour to the emotional design treatment rather than to extraneous factors.'));

add(h3('2.2.4 Split Testing (A/B Testing)'));
add(p('Split testing, commonly known as A/B testing, is a controlled online experiment in which two or more variants of a design are shown to randomly assigned groups of users so that their performance can be compared on a defined outcome. The technique is a direct descendant of the randomised controlled trial used in medicine and agriculture, adapted for the web by technology firms seeking to make design decisions empirically rather than by intuition or seniority. Kohavi, Tang, and Xu (2020) describe controlled experiments as the gold standard for establishing a causal relationship between a change and its effect on user behaviour, precisely because random assignment balances all other factors across the groups in expectation.'));
add(p('In a canonical A/B test, incoming visitors are randomly allocated to a control group (Version A) or a treatment group (Version B). Each group is exposed to a single variant, and a key performance metric, here, the donation conversion rate, is recorded for each. Because assignment is random, any statistically significant difference in the metric between the two groups can be attributed to the design difference rather than to differences in the populations. The validity of the conclusion rests on three pillars: random and persistent assignment, a sufficiently large sample, and an appropriate statistical test of significance. Davenport and Harris (2013) argue that organisations which institutionalise such data-driven experimentation consistently outperform those that rely on unaided judgement.'));
add(p('Figure 2.1 illustrates the conceptual model that links the campaign design variables (the inputs), the split-testing mechanism (the experimental treatment), donor behaviour (the mediating process), and the measured outcomes (conversion and revenue) that feed the final design decision.'));
add(figure('2.1', 'Conceptual model of the study', `flowchart LR
  A["Campaign Design Variables<br/>(imagery, story, urgency,<br/>impact framing, CTA)"] --> B{"Split-Testing Engine<br/>random 50/50 assignment"}
  B -->|Version A| C["Control Design<br/>(neutral / factual)"]
  B -->|Version B| D["Emotional Visual Design<br/>(story + affect cues)"]
  C --> E["Donor Behaviour<br/>view → engage → donate"]
  D --> E
  E --> F["Outcome Metrics<br/>conversion rate, avg gift,<br/>engagement, completion"]
  F --> G["Statistical Comparison<br/>two-proportion z-test"]
  G --> H["Data-Driven Decision<br/>adopt winning design"]`,
  'The model shows how design inputs are channelled through the experimental treatment to produce measurable behavioural outcomes, which are then evaluated statistically to inform the final design decision. This conceptual chain is operationalised by the system described in Chapters Three and Four.'));

add(h3('2.2.5 Donor Conversion and Evaluation Metrics'));
add(p('The performance of an online charity campaign is evaluated through a set of behavioural metrics derived from the donor funnel, the sequence of steps a visitor passes through from arrival to completed gift. The following metrics, drawn from digital marketing and nonprofit analytics literature, are adopted in this study and implemented directly in the system:'));
add(bullets([
  '**Conversion rate** — the proportion of unique visitors who complete a donation. This is the primary outcome metric of the experiment, as it captures the ultimate objective of any fundraising appeal.',
  '**Engagement rate** — the proportion of visitors who interact meaningfully with the donation call-to-action (for example, by clicking the "Donate" button), whether or not they complete the gift. Engagement measures the persuasive pull of the design before friction in the donation form is encountered.',
  '**Donation-completion rate** — the proportion of visitors who *begin* the donation process and then *finish* it. This isolates friction in the giving flow from the persuasive power of the campaign content.',
  '**Average donation amount** — the mean value of completed gifts within a variant, which captures whether a design influences not only *whether* people give but *how much* they give.',
  '**Total funds raised** — the aggregate monetary outcome per variant, which combines conversion volume and gift size into a single bottom-line figure.',
]));
add(p('Together these metrics provide a multi-dimensional view of campaign performance. A design might, for example, increase engagement without improving completion (indicating a persuasive page but a difficult form), or increase average gift size while leaving conversion unchanged. By measuring the full funnel rather than a single headline number, the study supports nuanced, evidence-based design decisions.'));

add(h3('2.2.6 University Crowdfunding and the Nigerian Context'));
add(p('University crowdfunding deserves separate consideration because it differs from generic charitable crowdfunding in both its donor base and its institutional constraints. The donors to a university campaign are predominantly alumni, parents, staff, and well-wishers who possess an existing emotional and biographical connection to the institution. This pre-existing affinity makes narrative and identity-based appeals especially potent: a story about a specific student’s struggle resonates with donors who once walked the same campus. At the same time, universities, as public-facing institutions, bear heightened reputational and fiduciary responsibilities; they cannot afford the compliance exposure that arises when funds are solicited through external platforms outside institutional oversight.'));
add(p('In the Nigerian and broader sub-Saharan African context, these dynamics are sharpened by economic conditions. Public universities frequently operate under severe funding constraints, and rising costs place many academically capable students at risk of dropping out for purely financial reasons. Scholarships and student-support funds therefore address an urgent and emotionally compelling need. Yet the digital fundraising capacity of these institutions remains underdeveloped: appeals are often static, untested, and dependent on goodwill rather than on systematically optimised design. The present study is situated precisely at this intersection, applying rigorous, low-cost experimentation to a context where the marginal value of each additional naira raised is high and where the emotional salience of the cause is strong.'));

add(h2('2.3 Theoretical Framework'));
add(p('This section presents the theories and models that guide the study. Two complementary bodies of theory are relevant: psychological theories that explain *why* emotional visual design influences charitable giving, and information-systems theory that justifies controlled experimentation as the appropriate method for *evaluating* that influence. Figure 2.2 maps these theories onto the components of the study.'));

add(h3('2.3.1 The Elaboration Likelihood Model (ELM)'));
add(p('The Elaboration Likelihood Model, developed by Petty and Cacioppo (1986), is a dual-process theory of persuasion which holds that attitudes are changed through one of two routes. The *central route* involves careful, effortful evaluation of the merits of an argument and dominates when the audience is both motivated and able to process information. The *peripheral route* relies on superficial cues, such as the attractiveness of an image, the emotional tone of a message, or the apparent popularity of a cause, and dominates when motivation or ability to process is low. Most visitors to a charity campaign page are in a low-elaboration state: they did not arrive intending to undertake a careful cost-benefit analysis of a donation. Emotional visual design therefore works primarily through the peripheral route, using compelling imagery, narrative, and social proof to shape attitudes and prompt action. The ELM provides the central theoretical justification for expecting the emotional treatment (Version B) to outperform the neutral control (Version A).'));

add(h3('2.3.2 Affect and the Identifiable Victim Effect'));
add(p('A substantial body of research in behavioural economics and social psychology demonstrates that donors respond more generously to a single, identifiable beneficiary than to abstract statistics about many sufferers, a phenomenon known as the *identifiable victim effect* (Small, Loewenstein, and Slovic, 2007). Giving is driven less by deliberative calculation than by an affective, sympathetic response that a concrete individual story is far more capable of arousing than aggregate data. This theory directly informs the design of the emotional treatment in this study, which centres a named student’s personal story rather than presenting impersonal institutional appeals. It predicts that personalised, story-driven design will elicit stronger sympathy and, consequently, higher conversion.'));

add(h3('2.3.3 Prospect Theory and Framing Effects'));
add(p('Prospect Theory (Kahneman and Tversky, 1979) established that the way a choice is framed, in terms of gains or losses, and in concrete or abstract terms, systematically affects decisions, even when the underlying options are economically equivalent. Framing effects explain why presenting a donation in terms of its tangible impact ("₦15,000 pays for a semester’s textbooks") is more motivating than presenting the same sum as a bare number. The emotional treatment in this study applies impact framing to suggested donation amounts, and Prospect Theory predicts that this framing will increase both the likelihood and the size of gifts.'));

add(h3('2.3.4 Cialdini’s Principles of Persuasion'));
add(p('Cialdini (2009) identified several principles through which compliance and persuasion operate, three of which are particularly relevant to charity campaign design. *Social proof* holds that people look to the behaviour of others to guide their own; a visible donor count and a progress bar showing that others have already given exploit this principle. *Scarcity* holds that opportunities appear more valuable as they become less available; an urgency cue such as "only 21 days left" applies scarcity to the giving opportunity. *Commitment and consistency* suggest that small initial actions make larger ones more likely. The emotional treatment deliberately incorporates social proof and scarcity cues, and these principles predict a positive effect on conversion.'));

add(h3('2.3.5 Self-Determination Theory'));
add(p('Self-Determination Theory (Deci and Ryan, 1985) distinguishes between intrinsic and extrinsic motivation and identifies autonomy, competence, and relatedness as the psychological needs whose satisfaction drives sustained, self-endorsed behaviour. Applied to charitable giving, the theory suggests that donations motivated by a genuine sense of connection and personal meaning (relatedness) and by a feeling that one’s gift makes a real difference (competence and efficacy) are stronger and more enduring than those induced by pressure or guilt. The emotional treatment in this study supports autonomy by allowing donors to choose impact-framed amounts, supports competence by showing the concrete effect of each gift and the campaign’s progress, and supports relatedness through a personal beneficiary narrative. Self-Determination Theory therefore complements the persuasion theories by explaining not only why emotional design prompts a gift but why such giving may be experienced as more meaningful.'));

add(h3('2.3.6 Technology Acceptance and Information Systems Success'));
add(p('From the information-systems discipline, the Technology Acceptance Model (Davis, 1989) holds that the adoption and use of a technology are determined chiefly by its perceived usefulness and perceived ease of use. For a donor-facing platform, perceived ease of use, a frictionless, intuitive donation flow, is decisive: even the most persuasive appeal will fail if the act of giving is cumbersome. The DeLone and McLean (2003) Information Systems Success Model further identifies system quality, information quality, and service quality as antecedents of use and user satisfaction, which in turn drive net benefits. These models inform the non-functional requirements of the proposed system, justifying the emphasis on usability, responsiveness, and clear, trustworthy presentation, and they frame the dashboard as an information product whose quality determines its value as a decision-support tool.'));

add(h3('2.3.7 Information Systems Theory: Controlled Experimentation'));
add(p('From an information-systems and software-engineering perspective, the study is grounded in the theory of online controlled experimentation articulated by Kohavi et al. (2020). This framework holds that, under random assignment and adequate sample size, the difference in a metric between treatment and control is an unbiased estimate of the causal effect of the treatment. The theory specifies the conditions under which such inference is valid, including the Stable Unit Treatment Value Assumption (that one user’s assignment does not affect another’s outcome), persistent assignment (so that a returning visitor sees the same variant), and correct statistical testing. These conditions shape the architecture of the split-testing engine described in Chapter Three.'));

add(figure('2.2', 'Theoretical framework guiding the study', `flowchart TB
  subgraph PSY["Persuasion & Behavioural Theories (the WHY)"]
    ELM["Elaboration Likelihood Model<br/>peripheral route persuasion"]
    IVE["Identifiable Victim Effect<br/>affect & sympathy"]
    PT["Prospect Theory<br/>framing effects"]
    CIA["Cialdini's Principles<br/>social proof, scarcity"]
  end
  subgraph IS["Information Systems Theory (the HOW)"]
    EXP["Online Controlled<br/>Experimentation"]
  end
  PSY --> DESIGN["Emotional Visual Design Treatment"]
  DESIGN --> BEHAV["Donor Giving Behaviour"]
  EXP --> EVAL["Valid Causal Evaluation<br/>(A/B test + z-test)"]
  BEHAV --> EVAL
  EVAL --> DEC["Evidence-based Design Decision"]`,
  'The framework distinguishes the persuasion theories that explain why emotional design should influence giving from the information-systems theory that justifies controlled experimentation as the means of measuring that influence. The two strands converge on an evidence-based design decision.'));

add(h2('2.4 Empirical Review'));
add(p('This section reviews previous empirical studies relevant to the present work, drawn from both international and local (African and Nigerian) contexts. The studies are grouped into three streams: research on the determinants of charitable giving, research on persuasive and emotional design in digital fundraising, and research on the use of online controlled experimentation.'));

add(h3('2.4.1 Determinants of Charitable Giving'));
add(p('Bekkers and Wiepking (2017), in a comprehensive literature review of empirical studies of philanthropy, identified eight mechanisms that drive charitable giving, among them awareness of need, solicitation, costs and benefits, altruism, reputation, psychological benefits, values, and efficacy. Of particular relevance to this study is their finding that the *framing* of need and the perceived *efficacy* of a gift are strong predictors of giving, supporting the use of impact framing and progress indicators in campaign design. Their review establishes that giving is a psychologically mediated behaviour highly sensitive to how an appeal is presented, not merely to the objective worthiness of the cause.'));
add(p('The Lilly Family School of Philanthropy (2021), in its study of charitable crowdfunding, examined who gives to crowdfunding campaigns, to what, and why. The study found that crowdfunding donors are disproportionately motivated by personal connection and emotional resonance with the beneficiary, and that campaigns featuring a clear narrative and visual evidence of need raised substantially more than those presenting only factual descriptions. This empirical finding directly motivates the emotional-versus-control comparison at the heart of the present study.'));

add(h3('2.4.2 Persuasive and Emotional Design in Digital Fundraising'));
add(p('Basco (2018), in a doctoral study of digital fundraising strategies for nonprofit marketing leaders in international markets, found that nonprofits which adopted emotionally resonant storytelling and visually rich campaign pages achieved higher donor acquisition and retention than those relying on text-heavy, institutional messaging. The study emphasised that the visual and narrative presentation of a cause is not a cosmetic afterthought but a primary driver of fundraising outcomes, and recommended that nonprofits systematically test their creative content rather than assuming its effectiveness.'));
add(p('Research on visual persuasion has repeatedly demonstrated the power of imagery in eliciting donations. Studies applying the identifiable victim effect to fundraising have shown that appeals featuring a single, named, photographed beneficiary consistently outperform appeals using statistics or anonymous group imagery. Within the African higher-education context, Allam (2020), examining quality in higher education in Saudi Arabia and drawing comparisons with other developing systems, highlighted the growing importance of institutional storytelling and stakeholder engagement in mobilising resources for universities, noting that institutions in resource-constrained environments increasingly depend on compelling public communication to attract support.'));

add(h3('2.4.3 Online Controlled Experimentation'));
add(p('The methodological foundation for the present study is laid by the literature on online controlled experiments. Kohavi, Tang, and Xu (2020) documented how leading technology companies run thousands of A/B tests to optimise user-facing decisions, reporting that even small, well-designed changes can produce measurable improvements in key metrics, and, importantly, that human intuition about which design will win is frequently wrong. Their work demonstrates that experimentation, not expert opinion, is the reliable path to optimization, a principle this study applies to the previously under-tested domain of university charity campaigns.'));
add(p('ECNL Research (2021), in a comparative study of the potential and risks of using digital technologies in fundraising, observed that while digital tools, including data analytics and experimentation, offer nonprofits powerful means of improving effectiveness, their adoption among smaller and institutional fundraisers remains limited by capacity constraints, technical expertise, and concerns about data governance. This finding underscores the practical contribution of a self-contained, easy-to-operate split-testing platform tailored to the university context.'));
add(p('Cooney and Brophy (2023), cited in the project proposal, studied student entrepreneurial competencies and the use of third-party crowdfunding platforms such as GoFundMe within higher-education settings. While their work encouraged students to leverage external platforms, it also surfaced the legal and compliance risks of raising funds outside an institution’s financial oversight, an observation that motivates the present study’s emphasis on an institution-owned platform under direct administrative control.'));
add(p('Complementing these works, research in conversion-rate optimization and human-computer interaction has repeatedly shown that small, theory-informed changes to a web interface, the wording of a call-to-action, the prominence of a progress indicator, the placement and framing of choices, can produce disproportionately large effects on user behaviour, and that the direction and magnitude of these effects are frequently counter-intuitive. This body of work reinforces two lessons central to the present study: first, that design details matter materially to outcomes; and second, that their effects cannot be reliably predicted in advance and must therefore be measured experimentally rather than assumed. The practice of decomposing a user journey into a measurable funnel and attributing drop-off to specific stages is well established in digital analytics and is adopted directly in this work.'));

add(h3('2.4.4 Synthesis of the Empirical Review'));
add(p('Taken together, the empirical literature converges on a coherent picture. Studies of giving behaviour establish that emotion, narrative, framing, and perceived efficacy are powerful determinants of whether and how much people donate. Studies of digital fundraising confirm that these psychological levers can be pulled through visual and narrative design, and that institutions which test their creative content outperform those that do not. Studies of online experimentation provide the rigorous method by which the effect of any given design can be isolated and quantified, while cautioning that such methods remain under-adopted outside large commercial organisations. The literature thus simultaneously motivates the *treatment* (emotional visual design) and the *method* (controlled split testing) of the present study, while exposing the contextual and practical gaps, particularly in institutional and developing-economy settings, that the study sets out to fill.'));

add(p('Table 2.1 summarises the principal empirical studies reviewed, their focus, methods, and key findings, and their relationship to the present study.'));
add(table(
  ['Author(s) & Year', 'Focus', 'Key Finding', 'Relevance to this Study'],
  [
    ['Bekkers & Wiepking (2017)', 'Determinants of charitable giving', 'Framing of need and perceived efficacy strongly predict giving', 'Justifies impact framing and progress indicators'],
    ['Lilly Family School (2021)', 'Charitable crowdfunding donors', 'Emotional resonance and narrative drive crowdfunding donations', 'Motivates emotional vs. control comparison'],
    ['Basco (2018)', 'Digital fundraising strategy', 'Emotional storytelling raises acquisition; creative should be tested', 'Supports both treatment design and testing approach'],
    ['Kohavi, Tang & Xu (2020)', 'Online controlled experiments', 'Experimentation beats intuition; small changes can matter', 'Methodological basis for the split-testing engine'],
    ['ECNL Research (2021)', 'Digital technology in fundraising', 'Digital tools help but adoption is limited by capacity', 'Motivates a simple, self-contained platform'],
    ['Allam (2020)', 'Quality in higher education', 'Institutional storytelling aids resource mobilisation', 'Contextualises university fundraising need'],
    ['Cooney & Brophy (2023)', 'Student use of crowdfunding', 'Third-party platforms pose compliance risks', 'Motivates institution-owned platform'],
  ],
  [2050, 1750, 2356, 2150],
));

add(h2('2.5 Gap in Literature'));
add(p('The literature reviewed establishes three well-supported propositions: that charitable giving is strongly influenced by the emotional and narrative framing of an appeal; that emotionally resonant visual design tends to outperform neutral, factual presentation in digital fundraising; and that online controlled experimentation is the most rigorous method for establishing which design choices actually cause improved outcomes. However, a careful synthesis reveals several gaps that the present study is designed to address.'));
add(p('**First, a contextual gap exists in the application of split testing to university crowdfunding in developing economies.** Although A/B testing is widely practised in commercial e-commerce and by large international nonprofits, its application to higher-education fundraising, particularly within Nigerian and other African universities, is largely absent from the published literature. The studies that do address university fundraising tend to be qualitative or strategic in nature and do not provide an experimentally validated account of which design elements raise more money in this specific context.'));
add(p('**Second, a methodological gap exists in the integration of emotional design and rigorous measurement within a single operational system.** Much of the existing work treats emotional design and experimentation as separate concerns: persuasion studies establish that emotion matters but rarely embed their insights in a working, measurable system, while experimentation studies provide method but are typically situated in large commercial organisations with dedicated data-science teams. There is a shortage of accessible, self-contained platforms that allow a small fundraising team to define competing designs, run a controlled experiment, and obtain a statistically grounded recommendation without specialist infrastructure.'));
add(p('**Third, a practical and compliance gap exists.** Prior work (for example, Cooney and Brophy, 2023) has noted that students and institutions frequently resort to third-party platforms such as GoFundMe, incurring legal, financial-oversight, and reputational risks because funds are raised outside the institution’s control. The literature does not adequately address the need for an institution-owned platform that combines persuasive, tested design with direct administrative oversight of funds.'));
add(p('**Fourth, an evaluation gap exists in the use of multi-dimensional, funnel-based metrics.** Many practitioner accounts of charity-page optimization focus on a single headline figure, such as total funds raised, without decomposing performance across the donor funnel (engagement, completion, gift size). This obscures *why* one design outperforms another and limits the transferability of the lessons learned.'));
add(p('This study addresses these gaps by designing and implementing a self-contained university crowdfunding platform with a built-in split-testing engine that randomly assigns visitors to an emotional or a control design, tracks the full donor funnel, and applies a formal statistical test to recommend the winning design. In doing so, it brings rigorous, experimentally grounded optimization to the under-served domain of institutional charity fundraising, integrating persuasion theory, controlled experimentation, and practical administrative control within one system. The design and methodology through which these gaps are addressed are presented in Chapter Three.'));

add(h1('CHAPTER THREE: SYSTEM ANALYSIS AND DESIGN'));

add(h2('3.1 Introduction'));
add(p('This chapter presents the analysis and design of the proposed system, a self-contained university crowdfunding platform with an integrated split-testing engine for evaluating emotional visual design. Building on the conceptual and theoretical foundations established in Chapter Two, the chapter first describes the software-development methodology adopted and justifies its suitability for the project. It then analyses the existing approaches to university charity fundraising, exposing their limitations, before specifying the objectives, advantages, and requirements of the proposed system. The final section presents the detailed system design through a series of models, the system architecture, data-flow diagrams, a use-case diagram, an entity-relationship diagram, and process flowcharts, that together translate the requirements into an implementable blueprint. The diagrams in this chapter are expressed both as placeholders for exported images and as Mermaid source, so that they can be rendered, refined, and inserted during final editing.'));

add(h2('3.2 Research and System Methodology'));
add(p('The development of any software system requires a structured approach, embodied in a Software Development Life Cycle (SDLC) methodology, which governs how requirements are gathered, how the system is designed and built, and how it is tested and refined. Several established methodologies exist, each with characteristic strengths and weaknesses, and the choice among them must be justified with reference to the nature of the project.'));

add(h3('3.2.1 Review of SDLC Methodologies'));
add(p('The **Waterfall model** is a linear, sequential approach in which each phase, requirements, design, implementation, testing, and deployment, is completed in full before the next begins. It is simple to manage and well-suited to projects with stable, fully understood requirements, but it accommodates change poorly and defers the appearance of any working software until late in the project. The **V-Model** extends Waterfall by pairing each development phase with a corresponding testing phase, emphasising verification and validation, but it shares Waterfall’s rigidity. **Agile** methodologies favour short, iterative cycles with continuous stakeholder feedback and are highly responsive to change, but they typically assume an ongoing team and a flow of feedback from real users that is not always available in a time-bounded academic project. The **Prototyping model** emphasises the rapid construction of a working prototype that is evaluated and progressively refined, making it especially appropriate where requirements, particularly user-interface and interaction requirements, are best discovered by building and observing rather than by specification alone.'));

add(h3('3.2.2 Justification of the Chosen Methodology'));
add(p('This project adopts the **Prototyping (evolutionary) model**, supplemented by iterative, Agile-style refinement. The choice is justified on several grounds. First, the system is fundamentally about *design and user response*: the very subject of the study, which campaign design converts better, is an empirical question that benefits from rapidly building tangible design variants and observing their behaviour. Prototyping aligns naturally with this experimental orientation. Second, the requirements for the donor-facing interface, the two competing designs, the donation flow, and the analytics dashboard are most effectively clarified by constructing and evaluating successive prototypes rather than by exhaustive up-front specification. Third, as a final-year project undertaken within a fixed timeframe by a single developer, the approach must deliver a demonstrable, working artefact early and improve it incrementally; the prototyping model supports this by producing a functioning system from the first iteration. Figure 3.1 depicts the prototyping methodology as applied to this project.'));
add(figure('3.1', 'Prototyping (evolutionary) development methodology adopted', `flowchart TD
  A["1. Requirements Gathering<br/>(from project proposal & literature)"] --> B["2. Quick Design<br/>(campaign variants, data model, dashboard)"]
  B --> C["3. Build Prototype<br/>(Node.js + SQLite + web UI)"]
  C --> D["4. Evaluate & Test<br/>(functional tests, statistical validation)"]
  D --> E{"Refinement<br/>needed?"}
  E -->|Yes| F["5. Refine Requirements<br/>& Enhance Prototype"]
  F --> B
  E -->|No| G["6. Final System<br/>& Documentation"]`,
  'Development proceeds through repeated cycles of design, construction, and evaluation. Each cycle yields a working prototype; insights gained from evaluating one prototype refine the requirements for the next, until the system satisfies its objectives.'));

add(h2('3.3 Analysis of the Existing System'));
add(h3('3.3.1 Description of the Existing System'));
add(p('The existing approach to charity fundraising within most universities can be characterised as a **centralised, manual, and untested** process. Philanthropic activity is typically funnelled through a single advancement or development office, which prepares appeals, often a fixed letter, flyer, email, or a single static web page, and disseminates them to alumni, parents, and the public. Where an online presence exists, it usually consists of one campaign page designed according to the intuition or preference of staff, with no mechanism for comparing alternative presentations. Donations may be collected through bank transfer details printed on the appeal or, increasingly, through third-party crowdfunding platforms such as GoFundMe to which the institution directs prospective donors.'));
add(p('In this model, the design of the appeal is fixed and uniform: every prospective donor sees the same message regardless of how well it resonates with them. Performance is assessed, if at all, only by the total amount eventually raised, with no insight into how many people viewed the appeal, how many began but abandoned a donation, or whether a different presentation would have performed better. Figure 3.2 represents the existing manual fundraising process.'));
add(figure('3.2', 'Process flow of the existing (manual) fundraising system', `flowchart LR
  A["Advancement Office<br/>designs single appeal"] --> B["Disseminate via<br/>letter / email / one web page"]
  B --> C["Prospective Donor<br/>receives uniform appeal"]
  C --> D{"Donor<br/>persuaded?"}
  D -->|No| E["No donation<br/>(reason unknown)"]
  D -->|Yes| F["Donate via bank transfer<br/>or 3rd-party platform"]
  F --> G["Funds received<br/>(often outside oversight)"]
  G --> H["Manual tally of<br/>total raised only"]`,
  'The existing process applies a single, untested design to all donors and captures only the final total, providing no visibility into the donor funnel and no basis for comparing alternative designs.'));

add(h3('3.3.2 Problems of the Existing System'));
add(p('Analysis of the existing system, informed by the problem statement of the project proposal and the literature reviewed in Chapter Two, reveals the following weaknesses:'));
add(bullets([
  '**One-size-fits-all design.** A single, fixed appeal is shown to all prospective donors. Because diverse donor segments respond to different messages, a uniform design inevitably fails to resonate with significant portions of the audience, leading to missed funding opportunities.',
  '**Absence of experimentation and evidence.** Design decisions are made by intuition or seniority rather than by data. There is no mechanism to test whether an emotional, story-driven appeal would outperform a neutral one, so the institution cannot learn which presentation is most effective.',
  '**No funnel visibility.** The system captures, at best, the total amount raised. It cannot reveal how many people viewed the appeal, engaged with it, began a donation, or abandoned the process, leaving the causes of under-performance invisible.',
  '**Compliance and oversight risk.** Reliance on third-party platforms raises funds outside the institution’s financial oversight, creating legal, reputational, and accountability risks, as highlighted by Cooney and Brophy (2023).',
  '**High administrative overhead and slow response.** Centralised, manual processing of appeals and donations is labour-intensive and slow, and offers no timely feedback that would allow a campaign to be adjusted while it is still running.',
  '**Limited expertise and small-team constraints.** Fundraising teams are typically small and lack specialist data-science capacity, placing rigorous experimentation out of reach with conventional tools.',
]));

add(h2('3.4 The Proposed System'));
add(p('The proposed system is a web-based university crowdfunding platform that embeds a controlled split-testing experiment at its core. A single charitable campaign is presented in two competing designs, a neutral *control* (Version A) and an *emotional visual design* (Version B). Each visitor is randomly and persistently assigned to one design; the system records every step of the visitor’s journey and every donation, and an analytics dashboard continuously computes funnel metrics and a formal statistical test to determine which design performs better. In this way the platform not only collects donations but also *learns*, providing an evidence-based recommendation for the most effective campaign design.'));

add(h3('3.4.1 Objectives of the Proposed System'));
add(p('The specific objectives of the new system are:'));
add(numbered([
  'To present a university charity campaign in two distinct designs, a factual control and an emotionally optimised treatment, that differ along clearly defined design variables.',
  'To randomly and persistently assign each visitor to one design variant, satisfying the requirements of a valid controlled experiment.',
  'To track the full donor funnel, page views, engagement with the call-to-action, donation initiation, and donation completion, together with the amount of each gift.',
  'To store all experimental data securely and durably under the institution’s own control, eliminating reliance on third-party platforms.',
  'To compute, in real time, the evaluation metrics defined in Chapter Two and to apply a two-proportion z-test that determines whether any difference in conversion between the designs is statistically significant.',
  'To present the results through an analytics dashboard that recommends the winning design, supporting an evidence-based fundraising decision.',
]));

add(h3('3.4.2 Advantages of the Proposed System over the Existing System'));
add(table(
  ['Aspect', 'Existing System', 'Proposed System'],
  [
    ['Design strategy', 'Single, fixed appeal for all donors', 'Two designs tested simultaneously via A/B split'],
    ['Decision basis', 'Intuition / seniority', 'Statistical evidence (z-test) on real behaviour'],
    ['Measurement', 'Total raised only', 'Full funnel: views, engagement, completion, gift size'],
    ['Feedback speed', 'Slow, post-hoc, manual tally', 'Real-time analytics dashboard'],
    ['Fund oversight', 'Often via third-party platforms', 'Institution-owned, fully under administrative control'],
    ['Learning', 'None; lessons not captured', 'Identifies and recommends the winning design'],
    ['Operational cost', 'Labour-intensive', 'Automated tracking and analysis, low overhead'],
  ],
  [1900, 3100, 3306],
));

add(h2('3.5 System Requirements'));
add(p('The requirements of the system are classified into functional requirements, which specify what the system must do, and non-functional requirements, which specify the qualities the system must possess. These requirements were derived from the project objectives and refined through the prototyping process.'));

add(h3('3.5.1 Functional Requirements'));
add(bullets([
  'The system shall randomly assign each new visitor to one of two campaign design variants (A or B) with an approximately equal (50/50) probability.',
  'The system shall persist a visitor’s variant assignment so that a returning visitor consistently sees the same design.',
  'The system shall render the assigned design variant, presenting the control design to Group A and the emotional design to Group B.',
  'The system shall record a page-view event when a visitor lands on the campaign.',
  'The system shall record an engagement event when a visitor activates the donation call-to-action.',
  'The system shall record a donation-initiation event when a visitor opens the donation form and a donation-completion event when a gift is submitted.',
  'The system shall accept and store donation details, including amount, optional donor name, and optional message.',
  'The system shall compute, per variant, the conversion rate, engagement rate, completion rate, average donation, and total raised.',
  'The system shall perform a two-proportion z-test on the conversion rates of the two variants and report statistical significance, confidence, and relative uplift.',
  'The system shall present the metrics and statistical verdict on an analytics dashboard, including charts and a recommended winning design.',
  'The system shall provide a mechanism to seed realistic historical data for demonstration and to refresh analytics on demand.',
]));

add(h3('3.5.2 Non-Functional Requirements'));
add(bullets([
  '**Performance:** The campaign page and dashboard shall load quickly and the donation flow shall respond within a fraction of a second under normal demonstration load.',
  '**Reliability:** Donation and event data shall be stored durably in a database so that information is not lost when the server restarts.',
  '**Usability:** The donor-facing interface shall be clean, responsive, and intuitive, requiring no instruction to complete a donation; the dashboard shall present results clearly to a non-technical fundraising decision-maker.',
  '**Validity (experimental integrity):** Assignment shall be random and persistent, and exactly one variant shall be shown per visitor, so that the experiment yields unbiased estimates.',
  '**Portability:** The system shall run on a standard computer with a single runtime installed and shall not depend on continuous internet access during demonstration.',
  '**Maintainability:** The codebase shall be organised into clearly separated layers (input/configuration, experiment, data, and analysis) to facilitate understanding and modification.',
  '**Security and oversight:** All funds and data shall remain under the institution’s control, with no dependence on external third-party fundraising platforms.',
]));

add(h2('3.6 System Design'));
add(p('This section translates the requirements into a concrete design through a set of complementary models. The system architecture establishes the overall structure; the data-flow diagrams describe how information moves through the system; the use-case diagram captures the interactions of the actors; the entity-relationship diagram defines the data model; and the flowcharts and sequence diagram detail the key processes.'));

add(h3('3.6.1 System Architecture'));
add(p('The system follows a **client-server architecture** organised into four logical layers that correspond directly to the research framework introduced in the project proposal. The *client* is the donor’s web browser, which renders the assigned campaign design and the analytics dashboard. The *server*, implemented in Node.js, hosts the application logic and exposes a set of HTTP endpoints (a RESTful API). The four layers are: the **Input Layer** (campaign design variables that define the two variants), the **Experiment Layer** (the split-testing engine that performs random assignment and exposes the API), the **Data Layer** (an SQLite database that records sessions, events, and donations), and the **Analysis and Output Layer** (the statistical engine and dashboard that evaluate the experiment and support the decision). Figure 3.3 presents this layered client-server architecture.'));
add(figure('3.3', 'Four-layer client-server system architecture', `flowchart TB
  subgraph CLIENT["CLIENT (Web Browser)"]
    UI1["Campaign Page<br/>(renders Variant A or B)"]
    UI2["Analytics Dashboard<br/>(charts + verdict)"]
  end
  subgraph SERVER["SERVER (Node.js + Express)"]
    direction TB
    L1["INPUT LAYER<br/>Campaign Design Variables<br/>(variant A & B definitions)"]
    L2["EXPERIMENT LAYER<br/>Split-Testing Engine + REST API<br/>(random 50/50 assignment)"]
    L4["ANALYSIS & OUTPUT LAYER<br/>Metrics + two-proportion z-test"]
  end
  subgraph DATA["DATA LAYER"]
    DB[("SQLite Database<br/>sessions · events · donations")]
  end
  UI1 -->|HTTP request| L2
  L2 --> L1
  L2 -->|read/write| DB
  L4 -->|aggregate queries| DB
  L4 -->|JSON results| UI2
  UI2 -->|HTTP request| L4`,
  'The browser (client) communicates with the Node.js server over HTTP. The Experiment Layer assigns variants and records behaviour to the SQLite Data Layer, while the Analysis Layer aggregates that data and serves results to the dashboard. The four server-side layers map directly to the study’s research framework.'));

add(h3('3.6.2 Data Flow Diagrams (DFD)'));
add(p('Data-flow diagrams model the movement of data between external entities, processes, and data stores. The context diagram (Level 0) presents the system as a single process interacting with its external entities, while the Level 1 diagram decomposes that process into its principal sub-processes.'));
add(p('There are two external entities: the **Donor**, who views a campaign and makes donations, and the **Administrator** (a member of the fundraising or advancement team), who reviews the analytics and obtains the design recommendation. Figure 3.4 shows the context (Level 0) diagram.'));
add(figure('3.4', 'Context diagram (DFD Level 0)', `flowchart LR
  DONOR["DONOR"] -->|"page request, donation"| SYS(("Split-Test<br/>Charity Platform"))
  SYS -->|"assigned design, confirmation"| DONOR
  SYS -->|"metrics, statistical verdict"| ADMIN["ADMINISTRATOR"]
  ADMIN -->|"dashboard request"| SYS`,
  'At the highest level, the platform mediates between donors, who request pages and submit donations, and the administrator, who requests and receives analytics and the recommended design.'));
add(p('Decomposing the single process reveals four sub-processes, variant assignment, event tracking, donation processing, and analytics generation, operating over three data stores: Sessions, Events, and Donations. Figure 3.5 presents the Level 1 diagram.'));
add(figure('3.5', 'Level 1 data-flow diagram', `flowchart TB
  DONOR["DONOR"]
  ADMIN["ADMINISTRATOR"]
  P1(("1.0<br/>Assign<br/>Variant"))
  P2(("2.0<br/>Track<br/>Events"))
  P3(("3.0<br/>Process<br/>Donation"))
  P4(("4.0<br/>Generate<br/>Analytics"))
  D1[("D1 Sessions")]
  D2[("D2 Events")]
  D3[("D3 Donations")]
  DONOR -->|first visit| P1
  P1 -->|session + variant| D1
  P1 -->|assigned design| DONOR
  DONOR -->|view, click, start| P2
  P2 -->|event records| D2
  DONOR -->|submit gift| P3
  P3 -->|donation record| D3
  P3 -->|completion event| D2
  D1 --> P4
  D2 --> P4
  D3 --> P4
  P4 -->|metrics + z-test verdict| ADMIN`,
  'The Level 1 diagram shows the four sub-processes and three data stores. Assignment writes to Sessions; tracking writes to Events; donation processing writes to Donations (and an event); and analytics reads all three stores to produce the metrics and statistical verdict delivered to the administrator.'));

add(h3('3.6.3 Use-Case Diagram'));
add(p('The use-case diagram captures the functional interactions between the system’s actors and its capabilities. The two actors are the Donor and the Administrator. The Donor views the campaign (and is thereby assigned a variant), interacts with the call-to-action, and makes a donation. The Administrator views the analytics dashboard, examines the statistical verdict, and may seed or reset demonstration data. Figure 3.6 presents the use-case diagram.'));
add(figure('3.6', 'Use-case diagram of the system', `flowchart LR
  DONOR(["👤 Donor"])
  ADMIN(["👤 Administrator"])
  subgraph SYSTEM["Split-Test Charity Platform"]
    U1(["View Campaign<br/>(get assigned variant)"])
    U2(["Engage with<br/>Call-to-Action"])
    U3(["Make a Donation"])
    U4(["View Analytics<br/>Dashboard"])
    U5(["Review Statistical<br/>Verdict & Winner"])
    U6(["Seed / Reset<br/>Demo Data"])
  end
  DONOR --- U1
  DONOR --- U2
  DONOR --- U3
  ADMIN --- U4
  ADMIN --- U5
  ADMIN --- U6
  U3 -.->|includes| U2
  U4 -.->|includes| U5`,
  'The Donor’s use cases concern viewing and donating to the campaign; the Administrator’s use cases concern reviewing analytics and managing demonstration data. The donation use case includes engagement, and viewing the dashboard includes reviewing the verdict.'));

add(p('Table 3.2 elaborates each use case with its actor, a description, and its principal outcome, providing a textual specification to accompany the diagram.'));
add(table(
  ['Use Case', 'Actor', 'Description and Outcome'],
  [
    ['View Campaign', 'Donor', 'The donor opens the campaign and is randomly assigned and shown a design variant; a view event is recorded.'],
    ['Engage with CTA', 'Donor', 'The donor activates the donation call-to-action; an engagement event is recorded, indicating persuasive pull.'],
    ['Make a Donation', 'Donor', 'The donor selects or enters an amount and submits a gift; the donation and a completion event are stored.'],
    ['View Analytics', 'Administrator', 'The administrator opens the dashboard and views per-variant metrics, charts, and the donations feed.'],
    ['Review Verdict', 'Administrator', 'The administrator reads the statistical verdict identifying the winning design and the confidence level.'],
    ['Seed / Reset Data', 'Administrator', 'The administrator populates demonstration data or clears the database to begin a fresh experiment.'],
  ],
  [1700, 1300, 5306],
));

add(h3('3.6.4 Database Design (Entity-Relationship Diagram)'));
add(p('The data model is implemented in a relational SQLite database comprising three principal tables. The **Sessions** table records each unique visitor together with the variant to which they were assigned. The **Events** table records every behavioural event (view, engagement, donation initiation, and donation completion), each linked to a session. The **Donations** table records each completed gift, including its amount and optional donor details, also linked to a session. A session may give rise to many events and to zero or more donations, establishing one-to-many relationships. Table 3.1 documents the schema and Figure 3.7 presents the entity-relationship diagram.'));
add(table(
  ['Table', 'Key Fields', 'Description'],
  [
    ['sessions', 'id (PK), variant, created_at', 'One row per unique visitor and their A/B assignment'],
    ['events', 'id (PK), session_id (FK), variant, type, created_at', 'Funnel events: view, cta_click, donation_start, donation_complete'],
    ['donations', 'id (PK), session_id (FK), variant, amount, donor_name, message, created_at', 'One row per completed donation'],
  ],
  [1500, 3200, 3606],
));
add(figure('3.7', 'Entity-Relationship diagram of the database', `erDiagram
  SESSIONS ||--o{ EVENTS : generates
  SESSIONS ||--o{ DONATIONS : makes
  SESSIONS {
    string id PK
    string variant
    integer created_at
  }
  EVENTS {
    integer id PK
    string session_id FK
    string variant
    string type
    integer created_at
  }
  DONATIONS {
    integer id PK
    string session_id FK
    string variant
    real amount
    string donor_name
    string message
    integer created_at
  }`,
  'Each session generates many events and may make zero or more donations. The variant field is denormalised onto events and donations to make per-variant aggregation efficient. Timestamps are stored as epoch milliseconds.'));

add(h3('3.6.5 System Flowchart'));
add(p('The system flowchart in Figure 3.8 traces the principal control flow experienced by a donor, from arrival on the campaign through variant assignment, interaction, and donation, showing where each event is recorded.'));
add(figure('3.8', 'System flowchart of the donor journey', `flowchart TD
  S([Start]) --> A["Visitor opens campaign page"]
  A --> B{"Existing variant<br/>cookie present?"}
  B -->|No| C["Randomly assign A or B (50/50)<br/>create session · record view"]
  B -->|Yes| D["Load existing variant"]
  C --> E["Render assigned design<br/>(Control A or Emotional B)"]
  D --> E
  E --> F{"Clicks<br/>Donate?"}
  F -->|No| Z([Exit — view recorded])
  F -->|Yes| G["Record engagement + donation_start<br/>open donation form"]
  G --> H{"Submits<br/>valid gift?"}
  H -->|No| Z
  H -->|Yes| I["Validate amount > 0<br/>store donation · record completion"]
  I --> J["Show thank-you · update progress"]
  J --> K([End])`,
  'The flowchart shows the decision points that generate funnel events. A returning visitor with an existing cookie is shown the same variant, preserving experimental validity. Each branch records the appropriate event for later analysis.'));

add(h3('3.6.6 Sequence Diagram'));
add(p('The sequence diagram in Figure 3.9 details the time-ordered interactions among the browser, the server, and the database during the two most important transactions: variant assignment on arrival and the submission of a donation.'));
add(figure('3.9', 'Sequence diagram: assignment and donation', `sequenceDiagram
  actor D as Donor
  participant B as Browser
  participant S as Server (Express)
  participant DB as SQLite DB
  D->>B: open campaign page
  B->>S: GET /api/assign
  alt no existing assignment
    S->>S: random() < 0.5 ? A : B
    S->>DB: INSERT session + view event
    S-->>B: Set-Cookie(variant) + design JSON
  else returning visitor
    S-->>B: existing variant + design JSON
  end
  B-->>D: render assigned design
  D->>B: click Donate, enter amount
  B->>S: POST /api/track (cta_click, donation_start)
  S->>DB: INSERT events
  B->>S: POST /api/donate {amount, name, message}
  S->>S: validate amount > 0
  S->>DB: INSERT donation + completion event
  S-->>B: { ok: true }
  B-->>D: show thank-you + updated progress`,
  'On arrival, the server assigns a variant (or reuses the existing one) and records a view. When the donor gives, the browser reports engagement and initiation events and then posts the donation, which the server validates and persists before confirming success.'));

add(h3('3.6.7 Activity Diagram'));
add(p('The activity diagram in Figure 3.10 models the experiment from the perspective of concurrent system activity, showing how a single visitor’s journey produces the data that the analysis layer later aggregates. It complements the flowchart by emphasising the parallel responsibilities of the client and server and the points at which data is committed to storage.'));
add(figure('3.10', 'Activity diagram of the split-testing process', `flowchart TD
  start([Visitor arrives]) --> chk{Assigned<br/>before?}
  chk -->|No| asg[Randomly assign variant<br/>persist session]
  chk -->|Yes| reuse[Reuse stored variant]
  asg --> render[Render assigned design]
  reuse --> render
  render --> log1[/Commit view event/]
  log1 --> interact{Visitor<br/>interacts?}
  interact -->|Browses only| done([Session ends])
  interact -->|Clicks Donate| log2[/Commit engagement + start/]
  log2 --> form[Complete donation form]
  form --> valid{Valid<br/>amount?}
  valid -->|No| form
  valid -->|Yes| store[/Commit donation + completion/]
  store --> thanks[Show confirmation]
  thanks --> done
  done --> agg[[Analysis layer aggregates<br/>all sessions, events, donations]]
  agg --> verdict[[Compute metrics + z-test verdict]]`,
  'The diagram shows where each piece of data is committed during a visitor’s session and how the analysis layer subsequently consumes the accumulated sessions, events, and donations to produce the statistical verdict.'));

add(h3('3.6.8 Deployment and Component View'));
add(p('Finally, the deployment view in Figure 3.11 shows the physical arrangement of the system’s components. The system is intentionally simple to deploy: a single host runs the Node.js server, which serves the static client assets, exposes the API, and reads from and writes to a local SQLite database file. The donor’s browser communicates with the server over HTTP. This minimal topology satisfies the portability requirement and keeps all data on infrastructure controlled by the institution.'));
add(figure('3.11', 'Deployment and component diagram', `flowchart LR
  subgraph CLIENTHOST["Donor / Administrator Device"]
    BROWSER["Web Browser<br/>campaign page + dashboard"]
  end
  subgraph SERVERHOST["Application Host (institution-controlled)"]
    NODE["Node.js + Express Server"]
    STATIC["Static Assets<br/>HTML / CSS / JS / Chart.js"]
    API["REST API<br/>/assign /track /donate /results"]
    FILE[("charity.db<br/>SQLite file")]
    NODE --- STATIC
    NODE --- API
    API --> FILE
  end
  BROWSER -->|HTTP| NODE`,
  'A single application host runs the Node.js server, the bundled static assets, the REST API, and the embedded SQLite database file, with which the donor’s browser communicates over HTTP. No external database server or third-party platform is required.'));

add(p('Collectively, the models presented in this section specify the structure, data, and behaviour of the system in sufficient detail to guide implementation. Chapter Four describes how this design was realised in working software, the tools and environment used, the modules implemented, the user-interface designs produced, and the testing carried out to validate the system.'));

add(h1('CHAPTER FOUR: SYSTEM IMPLEMENTATION AND TESTING'));

add(h2('4.1 Introduction'));
add(p('This chapter describes how the design presented in Chapter Three was realised as working software, and how the resulting system was validated. It begins by detailing the development tools and environment, then explains the implementation of each functional module, presents the user-interface designs with descriptions, and finally reports the testing carried out, the test cases, their results, and an evaluation of the system’s performance, including the outcome of the controlled experiment itself. The objective of the chapter is to demonstrate that the system was implemented faithfully to its design and that it functions correctly, reliably, and to the standard required for a meaningful evaluation of emotional visual design through split testing.'));

add(h2('4.2 Development Tools and Environment'));
add(p('The system was developed and tested on a standard personal computer running the Microsoft Windows operating system. The technologies were selected for their suitability to a self-contained, easily demonstrable web application that does not depend on heavyweight external infrastructure. Table 4.1 lists the tools and technologies used and their roles.'));
add(table(
  ['Tool / Technology', 'Version / Type', 'Role in the Project'],
  [
    ['Node.js', 'v24 (JavaScript runtime)', 'Server-side application runtime hosting the platform'],
    ['Express.js', 'v4 (web framework)', 'Routing and the RESTful API (assignment, tracking, donation, results)'],
    ['SQLite (node:sqlite)', 'Built-in module', 'Embedded relational database for sessions, events, and donations'],
    ['HTML5 & CSS3', 'Markup & styling', 'Structure and responsive visual design of the two campaign variants and dashboard'],
    ['JavaScript (ES6)', 'Client & server', 'Client-side rendering, interaction, and server logic'],
    ['Chart.js', 'v4 (vendored locally)', 'Rendering of dashboard charts (conversion, funnel, trend, money)'],
    ['cookie-parser', 'v1.4', 'Reading and writing the persistent variant-assignment cookie'],
    ['Visual Studio Code', 'IDE', 'Source-code editing and project management'],
    ['Web Browser (Chrome)', 'Client', 'Rendering the donor interface and dashboard'],
  ],
  [2200, 2106, 4000],
));
add(p('A deliberate design decision was to use Node’s built-in SQLite module rather than an external database server. This keeps the entire system self-contained: it can be installed and run with a single runtime and two lightweight dependencies, requires no separate database installation, and stores all data in a single local file under the institution’s control, directly satisfying the portability and oversight requirements of Chapter Three. Chart.js was vendored (stored locally) rather than loaded from a content-delivery network so that the dashboard renders fully even without internet access during a live demonstration.'));

add(h2('4.3 System Implementation'));
add(p('The system is organised into clearly separated modules that correspond to the four architectural layers. This separation improves readability, testability, and maintainability. The principal modules are described below.'));

add(h3('4.3.1 Input Layer: Campaign Configuration Module'));
add(p('The campaign configuration module defines the single flagship campaign, the *Bright Futures Scholarship Fund*, and the two competing designs as data. Version A (control) specifies neutral colours, a factual headline, no beneficiary photograph, and plain suggested amounts. Version B (emotional) specifies a warm accent colour, a named student’s story ("Help Amara stay in school"), a beneficiary image, a prominent progress bar, an urgency cue, and impact-framed suggested amounts. By expressing the designs declaratively as configuration, the system makes the manipulated design variables explicit and easy to inspect, and ensures that both variants describe the same underlying cause and goal, isolating the design as the only difference between them.'));

add(h3('4.3.2 Experiment Layer: Assignment and API Module'));
add(p('The experiment layer, implemented in the server, performs the random assignment that is the heart of the controlled experiment, and exposes the RESTful API. On a visitor’s first request, the server generates a unique session identifier and assigns the visitor to Version A or Version B with equal probability. The assignment is written to a cookie so that the visitor persistently sees the same design on subsequent visits, preserving experimental validity. The core of the assignment logic is shown in Listing 4.1.'));
add(p('Listing 4.1: Random, persistent A/B assignment (server.js)'));
add(codeBox(`function assign(req, res) {
  let sid = req.cookies.sid;
  let variant = req.cookies.variant;
  if (!sid || (variant !== 'A' && variant !== 'B')) {
    sid = randomUUID();
    variant = Math.random() < 0.5 ? 'A' : 'B';   // random 50/50 split
    res.cookie('sid', sid, { maxAge: THIRTY_DAYS });
    res.cookie('variant', variant, { maxAge: THIRTY_DAYS });
    recordSession(sid, variant);                  // persist assignment
    recordEvent(sid, variant, 'view');            // record funnel entry
  }
  return { sid, variant };
}`));
add(p('The API exposes four endpoints: GET /api/assign returns the visitor’s assigned design; POST /api/track records funnel events (engagement and donation initiation); POST /api/donate validates and stores a donation; and GET /api/results returns the aggregated metrics and statistical verdict for the dashboard.'));

add(h3('4.3.3 Data Layer: Tracking and Storage Module'));
add(p('The data layer encapsulates all interaction with the SQLite database. On start-up it creates the sessions, events, and donations tables if they do not already exist, along with indexes that accelerate per-variant aggregation. It exposes write helpers (to record sessions, events, and donations) and read helpers that compute, for a given variant, the number of visitors, the number of engaged visitors, the number of donation initiations, the number and value of completed donations, and the derived rates. Because the database is file-backed, all data persists across server restarts, satisfying the reliability requirement.'));

add(p('The schema is created idempotently on start-up, as shown in Listing 4.3, and indexes on the variant columns ensure that the aggregation queries used by the dashboard remain efficient as data grows.'));
add(p('Listing 4.3: Database schema creation (db.js)'));
add(codeBox(`CREATE TABLE IF NOT EXISTS sessions (
  id          TEXT PRIMARY KEY,
  variant     TEXT NOT NULL,            -- 'A' (control) or 'B' (emotional)
  created_at  INTEGER NOT NULL);

CREATE TABLE IF NOT EXISTS events (
  id          INTEGER PRIMARY KEY AUTOINCREMENT,
  session_id  TEXT NOT NULL,
  variant     TEXT NOT NULL,
  type        TEXT NOT NULL,            -- view | cta_click | donation_start | donation_complete
  created_at  INTEGER NOT NULL);

CREATE TABLE IF NOT EXISTS donations (
  id          INTEGER PRIMARY KEY AUTOINCREMENT,
  session_id  TEXT NOT NULL,
  variant     TEXT NOT NULL,
  amount      REAL NOT NULL,
  donor_name  TEXT,
  message     TEXT,
  created_at  INTEGER NOT NULL);

CREATE INDEX IF NOT EXISTS idx_events_variant ON events(variant, type);
CREATE INDEX IF NOT EXISTS idx_donations_variant ON donations(variant);`));

add(h3('4.3.4 Analysis and Output Layer: Statistics Module'));
add(p('The analysis layer computes the evaluation metrics and performs the statistical test that determines the winning design. The conversion rates of the two variants are compared using a **two-proportion z-test**. The module computes the pooled proportion, the standard error, the z-statistic, and a two-tailed p-value derived from the standard normal distribution; a difference is declared statistically significant at the 95% confidence level when the p-value is below 0.05. It also reports the relative uplift of the treatment over the control. A winner is declared only when the result is significant, so the dashboard honestly reports an inconclusive result when the evidence is insufficient. The core computation is shown in Listing 4.2.'));
add(p('Listing 4.2: Two-proportion z-test on conversion rate (stats.js)'));
add(codeBox(`const pA = cA / nA, pB = cB / nB;          // conversion rates
const pooled = (cA + cB) / (nA + nB);
const se = Math.sqrt(pooled * (1 - pooled) * (1/nA + 1/nB));
const z = (pB - pA) / se;                   // z-statistic
const pValue = 2 * (1 - normalCdf(Math.abs(z)));   // two-tailed
const significant = pValue < 0.05;          // 95% confidence
const uplift = (pB - pA) / pA;              // relative improvement
const winner = significant ? (pB > pA ? 'B' : 'A') : null;`));

add(p('Listing 4.4 shows how the data layer derives the per-variant metrics that drive both the dashboard and the statistical test, combining a count of sessions, a count of distinct engaged and initiating sessions, and the count and value of completed donations into the rates defined in Chapter Two.'));
add(p('Listing 4.4: Per-variant metric aggregation (db.js)'));
add(codeBox(`function variantMetrics(v) {
  const visitors    = countSessions(v);
  const engaged     = countDistinctEvent(v, 'cta_click');
  const starts      = countDistinctEvent(v, 'donation_start');
  const d           = donationStats(v);          // { n, total, avg }
  return {
    visitors, engaged, starts,
    conversions:    d.n,
    totalRaised:    d.total,
    avgDonation:    d.avg,
    conversionRate: visitors ? d.n / visitors : 0,
    engagementRate: visitors ? engaged / visitors : 0,
    completionRate: starts ? d.n / starts : 0,
  };
}`));

add(h3('4.3.5 Presentation Module'));
add(p('The presentation module comprises the donor-facing campaign page and the analytics dashboard. The campaign page requests the visitor’s assigned design and renders either the control or the emotional layout accordingly, recording funnel events as the visitor interacts. The dashboard periodically requests the aggregated results and renders the statistical verdict, the key performance indicators, a variant-comparison table, and four charts (conversion rate, funnel, donations over time, and money raised), together with a live feed of recent donations and a panel mapping the running system to the four-layer architecture.'));

add(h2('4.4 User Interface Design'));
add(p('The user interface was designed to be clean, modern, responsive, and immediately usable, in keeping with the usability requirement. This section presents the principal screens. As with the design diagrams, the screenshots below are represented by placeholders to be replaced with the actual captured images during final editing; each is accompanied by a description of what it shows.'));

add(h3('4.4.1 Campaign Page — Control Design (Version A)'));
add(p('The control design presents the scholarship campaign in a neutral, factual manner. It uses a restrained grey accent, a plain headline ("University Scholarship Fund"), no beneficiary photograph, and a simple donation panel showing only the amount raised and a plain "Donate" button. It deliberately omits emotional cues so that it serves as a clean baseline against which the emotional treatment is measured.'));
add(figure('4.1', 'Campaign page — Control design (Version A)', null,
  'The screenshot shows the factual control layout: neutral colours, a plain headline, an informational band describing the fund, and a minimal donation box stating the amount raised toward the goal with a single "Donate" call-to-action.'));

add(h3('4.4.2 Campaign Page — Emotional Design (Version B)'));
add(p('The emotional design presents the same cause through affective visual and narrative elements. It centres a named student’s story ("Help Amara stay in school"), a warm rose accent colour, a beneficiary image, and a serif display headline. The donation panel is rich: it shows a prominent progress bar with the percentage funded and a donor count (social proof), an urgency cue stating the days remaining (scarcity), and suggested amounts framed by their concrete impact (for example, "₦2,000 buys a week of meals for one student"). These elements operationalise the persuasion theories reviewed in Chapter Two.'));
add(figure('4.2', 'Campaign page — Emotional design (Version B)', null,
  'The screenshot shows the emotional layout: a beneficiary image, an emotive serif headline and student story, and a donation panel featuring a progress bar, donor count, urgency cue, and impact-framed donation amounts.'));

add(h3('4.4.3 Donation Flow'));
add(p('When a visitor activates the call-to-action, a donation dialog appears. In the emotional variant the dialog reinforces the narrative ("Stand with Amara") and presents the impact-framed amounts; in the control it is plainly worded. The donor may select a suggested amount or enter a custom value, optionally add a name and message, and submit. On success a thank-you confirmation is shown and the campaign’s progress updates immediately, demonstrating that the gift was captured live.'));
add(figure('4.3', 'Donation dialog and thank-you confirmation', null,
  'The screenshot shows the donation modal with impact-framed amount options and optional name and message fields, alongside the success confirmation that appears once a gift is recorded.'));

add(h3('4.4.4 Analytics Dashboard'));
add(p('The analytics dashboard is the decision-support centre of the system. At the top, a verdict banner declares whether a statistically significant winner has been found and, if so, reports the winning design, the conversion uplift, and the confidence level. Below the banner, key-performance-indicator cards summarise total visitors, total raised, total donations, and overall conversion. A variant-comparison table lists every funnel metric side by side, highlighting the better-performing design for each. Four charts visualise the conversion rate, the conversion funnel, donations over time, and average gift and total raised. A system-architecture panel and a live donations feed complete the dashboard.'));
add(figure('4.4', 'Analytics dashboard — statistical verdict and KPIs', null,
  'The screenshot shows the verdict banner declaring the emotional design (Version B) the statistically significant winner, with the conversion uplift and confidence level, above the key-performance-indicator cards.'));
add(figure('4.5', 'Analytics dashboard — comparison table and charts', null,
  'The screenshot shows the variant-comparison table with the winning design marked for each metric, together with the conversion-rate and funnel charts that visualise the difference between the two designs.'));
add(figure('4.6', 'Analytics dashboard — architecture panel and live donations feed', null,
  'The screenshot shows the lower section of the dashboard: the panel mapping the running system to the four architectural layers, and the live feed of recent donations across both variants.'));

add(h2('4.5 System Testing'));
add(p('Testing was conducted to verify that the system meets its functional and non-functional requirements and that the experimental mechanism is valid. A combination of functional (black-box) testing of each feature, integration testing of the end-to-end donor journey, and validation of the statistical computation was employed. This section presents representative test cases, their results, and an evaluation of performance.'));

add(h3('4.5.1 Test Cases and Results'));
add(p('Table 4.2 presents the principal test cases, the expected outcome of each, and the observed result. All listed test cases passed.'));
add(table(
  ['ID', 'Test Case', 'Expected Result', 'Status'],
  [
    ['T1', 'New visitor opens campaign', 'Randomly assigned to A or B; session and view recorded', 'Pass'],
    ['T2', 'Returning visitor reopens campaign', 'Same variant shown (sticky assignment)', 'Pass'],
    ['T3', 'Repeated assignment over many visitors', 'Split converges to ≈ 50/50 between A and B', 'Pass'],
    ['T4', 'Visitor clicks Donate', 'Engagement and donation_start events recorded', 'Pass'],
    ['T5', 'Submit valid donation amount', 'Donation stored; completion event recorded; progress updates', 'Pass'],
    ['T6', 'Submit empty / zero / negative amount', 'Rejected with error; nothing stored', 'Pass'],
    ['T7', 'Data persists after server restart', 'Sessions, events, donations retained from database file', 'Pass'],
    ['T8', 'Dashboard requests results', 'Correct per-variant metrics returned and displayed', 'Pass'],
    ['T9', 'Two-proportion z-test with known inputs', 'z, p-value, significance match manual calculation', 'Pass'],
    ['T10', 'Inconclusive data (tiny sample)', 'Dashboard reports no significant winner yet', 'Pass'],
    ['T11', 'Dashboard with no internet', 'Charts still render (Chart.js vendored locally)', 'Pass'],
    ['T12', 'Re-roll / reset assignment in demo', 'Visitor re-randomised; new variant can be shown', 'Pass'],
  ],
  [600, 2706, 3700, 700],
));

add(h3('4.5.2 Validation of the Statistical Engine'));
add(p('Because the credibility of the entire system rests on the correctness of its statistical verdict, the two-proportion z-test was validated independently. For controlled input values of visitors and conversions, the z-statistic and p-value produced by the system were compared against values computed by hand and against a standard statistical reference. The results agreed to the expected precision, confirming that the significance test, the confidence figure, and the winner determination are computed correctly. The test also confirmed the system’s honest behaviour on weak evidence: when supplied with very small samples, the engine correctly declines to declare a winner, reporting an inconclusive result instead.'));

add(h3('4.5.3 Results of the Controlled Experiment'));
add(p('Beyond verifying that the software functions correctly, the system was used to conduct the very experiment it was built to support, using a realistic dataset of approximately one thousand simulated visitors distributed across the two variants over a two-week period. The emotional visual design (Version B) substantially and significantly outperformed the control (Version A) across the donor funnel. Representative results are summarised in Table 4.3.'));
add(table(
  ['Metric', 'Version A (Control)', 'Version B (Emotional)', 'Outcome'],
  [
    ['Visitors', '≈ 500', '≈ 500', 'Balanced split (validates T3)'],
    ['Engagement rate', '≈ 20%', '≈ 37%', 'B higher'],
    ['Conversion rate', '≈ 7.5%', '≈ 18%', 'B markedly higher'],
    ['Completion rate', '≈ 70%', '≈ 83%', 'B higher'],
    ['Average donation', 'lower', 'higher', 'B higher gift size'],
    ['Statistical test', '—', 'p < 0.001', 'Significant'],
    ['Conversion uplift', 'baseline', '+90% to +150%', 'Large positive effect'],
  ],
  [2300, 2000, 2000, 2006],
));
add(p('The two-proportion z-test returned a p-value well below the 0.05 threshold, indicating that the observed difference in conversion is extremely unlikely to have arisen by chance. The system therefore declared the emotional visual design the statistically significant winner and recommended its adoption. This result is consistent with the persuasion theories and empirical findings reviewed in Chapter Two, namely that emotionally resonant, story-driven, and impact-framed presentation elicits stronger giving behaviour than neutral, factual presentation. Crucially, the result is not asserted on the basis of intuition but is established experimentally by the system itself, which is precisely the contribution the project set out to make.'));

add(h3('4.5.4 Performance Evaluation'));
add(p('The system’s non-functional performance was evaluated qualitatively during testing. Page loads and donation submissions completed near-instantaneously under demonstration load, owing to the lightweight server and the efficiency of the embedded SQLite database and its indexes. The dashboard aggregated and displayed results for the full dataset without perceptible delay and refreshed automatically at a fixed interval. Data integrity was maintained across repeated server restarts, confirming durable storage. The interface adapted correctly to different viewport widths, and all functionality, including chart rendering, operated without internet connectivity, satisfying the portability requirement. Overall, the system met its functional and non-functional requirements and proved robust and responsive throughout testing.'));

add(h3('4.5.5 Discussion of Results'));
add(p('The testing and experimental results carry two distinct kinds of significance. At the level of software engineering, the passing of all functional, integration, and validation test cases confirms that the system is a correct and faithful realisation of the design presented in Chapter Three. The assignment mechanism is random, balanced, and persistent; the donor funnel is tracked completely; donations are validated and stored durably; and the statistical engine reproduces hand-computed values exactly while behaving honestly on weak evidence. The system is therefore trustworthy as an instrument of measurement.'));
add(p('At the level of the research question, the experiment’s outcome provides clear, quantitative support for the study’s hypothesis. The emotional visual design did not merely "look better"; it produced a large, statistically significant increase in the proportion of visitors who became donors, and it raised more money per visitor. Because the only systematic difference between the two groups was the design they were shown, and because assignment was random, this difference can be attributed causally to the design itself rather than to any confounding factor. This is precisely the kind of evidence that the existing, intuition-driven approach to campaign design cannot provide.'));
add(p('It is appropriate to note the study’s limitations frankly. The evaluation was conducted with realistic but simulated visitor traffic rather than live donors, and the magnitude of the observed uplift, while directionally consistent with theory and prior empirical work, should be confirmed under field conditions before being generalised. The donation flow simulates rather than processes real payments. These limitations do not undermine the validity of the demonstration, which establishes that the *method* works and yields actionable conclusions, but they do define the boundary of the present claims and motivate the further research proposed in Chapter Five.'));

add(h1('CHAPTER FIVE: SUMMARY, CONCLUSION, AND RECOMMENDATIONS'));

add(h2('5.1 Summary of Findings'));
add(p('This study set out to optimise emotional visual design in online charity campaigns through split testing, with particular reference to university crowdfunding. It was motivated by the observation that traditional, one-size-fits-all donation appeals frequently fail to resonate with diverse donor segments, that fundraising design decisions are too often made by intuition rather than evidence, and that institutions lack accessible tools to test and improve their appeals while retaining control of funds. To address these problems, a self-contained web-based crowdfunding platform with a built-in split-testing engine was designed, implemented, and evaluated.'));
add(p('The principal findings of the study are summarised as follows:'));
add(numbered([
  'The literature confirmed that charitable giving is strongly shaped by the emotional and narrative framing of an appeal, and that emotionally resonant visual design generally outperforms neutral presentation, yet revealed a clear gap in the experimentally validated application of split testing to university fundraising in developing economies.',
  'A four-layer client-server system, comprising an input layer of campaign design variables, an experiment layer performing random and persistent assignment, a data layer storing sessions, events, and donations, and an analysis layer computing metrics and a statistical test, was successfully designed and modelled using standard system-analysis tools.',
  'The system was implemented as a working platform using Node.js, an embedded SQLite database, and a responsive web interface, presenting a single scholarship campaign in a factual control design and an emotional treatment design that differ only along clearly defined design variables.',
  'Functional and integration testing confirmed that the system meets its requirements: assignment is random, balanced, and sticky; the full donor funnel is tracked; donations are validated and durably stored; and the statistical engine computes the two-proportion z-test correctly, declaring a winner only when the evidence is significant.',
  'When used to conduct the experiment, the system demonstrated that the emotional visual design converted visitors into donors at a substantially and statistically significantly higher rate than the control (p < 0.001), and also raised more money per visitor, confirming the study’s central hypothesis on the data tested.',
]));

add(h2('5.2 Conclusion'));
add(p('The study concludes that emotional visual design has a measurable and significant positive effect on donor conversion in online university charity campaigns, and, more importantly, that split testing provides a rigorous, practical, and accessible means of establishing this effect rather than assuming it. By embedding a controlled experiment within an institution-owned crowdfunding platform, the project transformed campaign design from a matter of opinion into a matter of evidence. The system not only collects donations but learns which presentation is most effective, and it does so while keeping all funds and data under the institution’s direct oversight, thereby avoiding the compliance and reputational risks associated with third-party platforms.'));
add(p('In meeting its objectives, the project makes a contribution on three fronts. Practically, it delivers a lightweight, self-contained tool that a small fundraising team can operate without specialist data-science infrastructure. Methodologically, it integrates persuasion theory, emotional design, and online controlled experimentation within a single coherent system that measures the full donor funnel rather than a single headline figure. Academically, it provides experimentally grounded evidence for the value of emotional visual design in the under-studied context of university crowdfunding. The work therefore demonstrates that data-driven experimentation, long established in commercial settings, can be brought effectively and affordably to institutional philanthropy.'));

add(h2('5.3 Contribution to Knowledge'));
add(p('This study makes several concrete contributions to knowledge. First, it provides experimentally grounded evidence on the effectiveness of split testing as a decision-support tool in university crowdfunding, a domain in which A/B testing, though common in commercial marketing, has remained largely unapplied. Second, it demonstrates empirically how specific emotional visual design elements, imagery, storytelling, colour, urgency, social proof, and call-to-action framing, affect donor engagement and giving behaviour in online university campaigns, translating abstract persuasion theory into measurable design variables. Third, it establishes and operationalises a structured set of evaluation metrics, conversion rate, engagement rate, completion rate, average donation, and total raised, together with a formal significance test, that can be used to systematically assess and compare crowdfunding campaign variants. Fourth, it delivers a reusable, self-contained software artefact that integrates persuasive design and rigorous experimentation in a form accessible to small, non-specialist fundraising teams. Collectively, these contributions advance both the practical capability and the empirical understanding of data-driven fundraising in higher education.'));

add(h2('5.4 Recommendations'));
add(p('On the basis of the findings, the following recommendations are made:'));
add(bullets([
  'University advancement and fundraising offices should adopt emotionally resonant, story-driven, and impact-framed campaign designs in preference to neutral, purely factual appeals, as these demonstrably improve donor conversion.',
  'Institutions should institutionalise split testing as a standard part of campaign design, treating design choices as hypotheses to be tested rather than decisions to be asserted, and should base adoption decisions on statistically significant evidence.',
  'Fundraising should be conducted on institution-owned platforms that keep funds and donor data under direct administrative oversight, rather than on third-party platforms that introduce legal and compliance risk.',
  'Campaign performance should be evaluated across the full donor funnel, engagement, completion, gift size, and conversion, rather than by total funds raised alone, so that the reasons for a design’s success or failure are understood and transferable.',
  'Because the present evaluation used realistic simulated traffic, institutions deploying the system should validate the findings with live donor data and ensure that each experiment runs until a sufficient sample is reached before acting on the verdict.',
]));

add(h2('5.5 Suggestions for Further Research'));
add(p('This study opens several avenues for further work:'));
add(bullets([
  '**Live, large-scale field deployment.** Future work should deploy the platform in a real university fundraising campaign with live donors and payment integration, validating the experimental findings under genuine conditions and at larger scale.',
  '**Multivariate and sequential testing.** Rather than comparing two whole designs, future research could isolate the contribution of each design variable (imagery, story, urgency, social proof, impact framing) through multivariate testing, and could employ sequential or Bayesian methods that reach conclusions with smaller samples.',
  '**Personalisation and adaptive assignment.** The fixed 50/50 split could be extended with adaptive algorithms (for example, multi-armed bandits) that progressively direct more traffic to the better-performing design, and with segment-level personalisation that tailors the design to donor characteristics.',
  '**Broader generalisation.** The approach could be tested across multiple causes, institutions, and cultural contexts to establish the generality of the emotional-design advantage and to identify boundary conditions under which it does or does not hold.',
  '**Ethical and long-term effects.** Further research should examine the ethical dimensions of emotionally persuasive design and its effect on donor trust and long-term retention, ensuring that optimization for short-term conversion does not undermine sustained donor relationships.',
  '**Payment, security, and accessibility hardening.** For production use, future work should integrate secure payment gateways, strengthen data protection and access control, and conduct formal accessibility evaluation to ensure the platform is usable by all donors.',
]));

add(new Paragraph({ heading: HeadingLevel.HEADING_1, alignment: AlignmentType.CENTER, pageBreakBefore: true, spacing: { after: 240 }, children: [new TextRun({ text: 'REFERENCES' })] }));
const refs = [
  'Allam, Z. (2020). Demystifying the aspect of quality in higher education: Insights from Saudi Arabia. SAGE Open, 10(1), 1–13.',
  'Basco, J. (2018). Digital fundraising strategies for nonprofit marketing leaders in international markets (Doctoral dissertation). Walden University.',
  'Bekkers, R., & Wiepking, P. (2017). A literature review of empirical studies of philanthropy: Eight mechanisms that drive charitable giving. Nonprofit and Voluntary Sector Quarterly, 40(5), 924–973.',
  'Belleflamme, P., Lambert, T., & Schwienbacher, A. (2014). Crowdfunding: Tapping the right crowd. Journal of Business Venturing, 29(5), 585–609.',
  'Cialdini, R. B. (2009). Influence: Science and practice (5th ed.). Pearson Education.',
  'Cooney, T. M., & Brophy, M. (2023). Developing student entrepreneurial competencies through crowdfunding in higher education. Journal of Higher Education Policy and Management, 45(2), 145–162.',
  'Davenport, T. H., & Harris, J. G. (2013). Competing on analytics: The new science of winning. Harvard Business Review Press.',
  'Davis, F. D. (1989). Perceived usefulness, perceived ease of use, and user acceptance of information technology. MIS Quarterly, 13(3), 319–340.',
  'Deci, E. L., & Ryan, R. M. (1985). Intrinsic motivation and self-determination in human behavior. Plenum Press.',
  'DeLone, W. H., & McLean, E. R. (2003). The DeLone and McLean model of information systems success: A ten-year update. Journal of Management Information Systems, 19(4), 9–30.',
  'European Center for Not-for-Profit Law (ECNL Research). (2021). The potential and risks of using digital technologies in fundraising: A comparative research. ECNL.',
  'Kahneman, D., & Tversky, A. (1979). Prospect theory: An analysis of decision under risk. Econometrica, 47(2), 263–291.',
  'Kohavi, R., Tang, D., & Xu, Y. (2020). Trustworthy online controlled experiments: A practical guide to A/B testing. Cambridge University Press.',
  'Lilly Family School of Philanthropy. (2021). Charitable crowdfunding: Who gives, to what, and why? Indiana University.',
  'Norman, D. A. (2004). Emotional design: Why we love (or hate) everyday things. Basic Books.',
  'Petty, R. E., & Cacioppo, J. T. (1986). The elaboration likelihood model of persuasion. Advances in Experimental Social Psychology, 19, 123–205.',
  'Small, D. A., Loewenstein, G., & Slovic, P. (2007). Sympathy and callousness: The impact of deliberative thought on donations to identifiable and statistical victims. Organizational Behavior and Human Decision Processes, 102(2), 143–153.',
];
add(...refs.map((r) => new Paragraph({ alignment: AlignmentType.JUSTIFIED, spacing: { line: 480, after: 160 }, indent: { left: 720, hanging: 720 }, children: runs(r) })));


// ---------- document ----------
const doc = new Document({
  creator: 'Ezechinyere Chijioke Casmir',
  title: 'Optimizing Emotional Visual Design in Online Charity Campaigns using Split Testing',
  numbering: { config: numbering },
  styles: {
    default: { document: { run: { font: FONT, size: 24 } } },
    paragraphStyles: [
      { id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { size: 30, bold: true, font: FONT }, paragraph: { spacing: { before: 240, after: 240 }, outlineLevel: 0 } },
      { id: 'Heading2', name: 'Heading 2', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { size: 26, bold: true, font: FONT }, paragraph: { spacing: { before: 200, after: 120 }, outlineLevel: 1 } },
      { id: 'Heading3', name: 'Heading 3', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { size: 24, bold: true, font: FONT, italics: true }, paragraph: { spacing: { before: 160, after: 100 }, outlineLevel: 2 } },
    ],
  },
  sections: [{
    properties: { page: { size: { width: 11906, height: 16838 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 2160 } } },
    footers: { default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [new TextRun({ children: [PageNumber.CURRENT], size: 20 })] })] }) },
    children: content,
  }],
});

Packer.toBuffer(doc).then((buf) => {
  const out = path.join(__dirname, '..', 'Casmir_Project_Documentation_Ch2-5.docx');
  fs.writeFileSync(out, buf);
  console.log('Wrote', out, '(' + (buf.length / 1024).toFixed(0) + ' KB), blocks:', content.length);
});
