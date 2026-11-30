// Input Layer — Campaign Design Variables.
// One flagship university campaign, presented in two competing designs:
//   Version A = Control (standard, factual, neutral design)
//   Version B = Treatment (emotional visual design: story, imagery, urgency, impact framing)

export const CAMPAIGN = {
  id: 'scholarship-fund-2026',
  org: 'GiveU',
  title: 'Bright Futures Scholarship Fund',
  beneficiary: 'Faculty of Computing students facing financial hardship',
  goal: 5000000,           // ₦5,000,000 target
  currency: '₦',
  deadlineDays: 21,
};

export const VARIANTS = {
  // -------- CONTROL --------
  A: {
    key: 'A',
    shortLabel: 'Control (Standard)',
    designType: 'Standard / factual design',
    // copy
    headline: 'University Scholarship Fund',
    subhead: 'Donations support tuition assistance for students in the Faculty of Computing.',
    body: 'The Bright Futures Scholarship Fund accepts contributions to help cover tuition and academic fees for eligible students. All funds are administered by the university advancement office. Please consider making a contribution.',
    cta: 'Donate',
    // design variables under test
    accent: '#4b5563',          // neutral grey
    showImage: false,
    showStory: false,
    showProgress: false,        // no prominent progress bar
    showUrgency: false,
    showImpact: false,          // no "what your money does" framing
    suggestedAmounts: [1000, 5000, 10000, 25000],
  },

  // -------- EMOTIONAL TREATMENT --------
  B: {
    key: 'B',
    shortLabel: 'Emotional Design',
    designType: 'Emotional visual design',
    headline: 'Help Amara stay in school.',
    subhead: 'She is 200 lines of code away from her dream — and one semester away from dropping out.',
    body: 'Amara is a second-year Computer Science student who scored top of her class. When her father fell ill, her family could no longer afford her fees. With your help, she — and 40 students like her — can finish the semester they fought so hard to start.',
    story: {
      quote: '“I don’t want my dream to end because of money. This degree is the way I lift my whole family.”',
      author: 'Amara O., 2nd-year Computer Science',
    },
    cta: 'Give Amara a future',
    accent: '#e11d48',          // warm, urgent rose
    showImage: true,
    showStory: true,
    showProgress: true,         // prominent progress bar + donor count
    showUrgency: true,          // countdown / "X days left"
    showImpact: true,           // impact framing on each amount
    suggestedAmounts: [
      { value: 2000,  impact: 'Buys a week of meals for one student' },
      { value: 5000,  impact: 'Covers a month of transport to campus' },
      { value: 15000, impact: 'Pays for required textbooks for a semester' },
      { value: 50000, impact: 'Funds an exam registration in full' },
    ],
  },
};
