'use strict';
/**
 * Nevada Estate Planning Document Generator
 * Generates: Last Will & Testament, Revocable Living Trust,
 *            Durable Power of Attorney, Advance Healthcare Directive
 * Usage: node generate_docs.js <input.json> <output.docx>
 * DRAFT templates for attorney review only.
 */

const {
  Document, Packer, Paragraph, TextRun, HeadingLevel, AlignmentType,
  PageBreak, BorderStyle, UnderlineType, Header, Footer, PageNumber,
} = require('docx');
const fs = require('fs');

const [,, inputPath, outputPath] = process.argv;
if (!inputPath || !outputPath) { console.error('Usage: node generate_docs.js <input.json> <output.docx>'); process.exit(1); }
const data = JSON.parse(fs.readFileSync(inputPath, 'utf8'));

// ─── Helpers ──────────────────────────────────────────────────────────────────
function fmtDate(s) {
  if (!s) return '_______________';
  try {
    const [y,m,d] = s.split('-').map(Number);
    const months = ['January','February','March','April','May','June','July','August','September','October','November','December'];
    return `${months[m-1]} ${d}, ${y}`;
  } catch(_) { return s || '_______________'; }
}
function bl(v) { return (v && String(v).trim()) ? String(v).trim() : '_______________'; }
function fullName(obj) {
  if (!obj) return '_______________';
  const parts = [obj.first_name, obj.middle_name, obj.last_name].filter(Boolean);
  return parts.length ? parts.join(' ') : '_______________';
}

const FONT = 'Times New Roman';
const SZ = 24; // 12pt

function pDraft() {
  return new Paragraph({
    alignment: AlignmentType.CENTER,
    spacing: { before: 0, after: 200 },
    border: {
      top:    { style: BorderStyle.SINGLE, size: 8, color: 'CC0000', space: 4 },
      bottom: { style: BorderStyle.SINGLE, size: 8, color: 'CC0000', space: 4 },
    },
    children: [new TextRun({ text: 'DRAFT — FOR ATTORNEY REVIEW ONLY — NOT A FINAL LEGAL DOCUMENT', font: FONT, size: 18, bold: true, color: 'CC0000' })],
  });
}
function pTitle(text) {
  return new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 160, after: 80 },
    children: [new TextRun({ text, font: FONT, size: 32, bold: true, allCaps: true })] });
}
function pArticle(text) {
  return new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 280, after: 100 },
    children: [new TextRun({ text, font: FONT, size: SZ, bold: true, allCaps: true })] });
}
function pBody(text, opts = {}) {
  return new Paragraph({
    alignment: opts.center ? AlignmentType.CENTER : opts.left ? AlignmentType.LEFT : AlignmentType.BOTH,
    indent: opts.indent ? { left: 720 } : undefined,
    spacing: { before: 120, after: 120, line: 480 },
    children: [new TextRun({ text, font: FONT, size: SZ, bold: opts.bold || false, italics: opts.italic || false })],
  });
}
function pBlank() {
  return new Paragraph({ spacing: { before: 80, after: 80 }, children: [new TextRun({ text: '', font: FONT, size: SZ })] });
}
function pBreak() { return new Paragraph({ children: [new PageBreak()] }); }
function sigBlock(label, name = '') {
  return [
    new Paragraph({ spacing: { before: 360, after: 0 }, children: [new TextRun({ text: '_'.repeat(52), font: FONT, size: SZ })] }),
    new Paragraph({ spacing: { before: 0, after: 60 }, children: [new TextRun({ text: label, font: FONT, size: SZ, bold: true })] }),
    ...(name ? [new Paragraph({ spacing: { before: 0, after: 120 }, children: [new TextRun({ text: `Printed Name: ${name}`, font: FONT, size: SZ })] })] : []),
  ];
}
function notaryBlock(county) {
  return [
    pBlank(),
    pBody(`STATE OF NEVADA`, { bold: true, left: true }),
    pBody(`COUNTY OF ${bl(county).toUpperCase()}`, { bold: true, left: true }),
    pBlank(),
    pBody('This instrument was acknowledged before me on __________________________, by __________________________.', { left: true }),
    pBlank(),
    ...sigBlock('Notary Public, State of Nevada'),
    pBody('My Commission Expires: _______________', { left: true }),
    pBlank(),
  ];
}

// ─── WILL ─────────────────────────────────────────────────────────────────────
function generateWill(d) {
  const pName  = fullName(d.personal);
  const city   = bl(d.personal?.city);
  const county = bl(d.personal?.county);
  const dob    = fmtDate(d.personal?.dob);
  const addr   = bl(d.personal?.address);
  const zip    = bl(d.personal?.zip);
  const married = d.marital_status === 'married';
  const spouse  = fullName(d.spouse);
  const kids    = (d.children || []).filter(c => c.name);
  const minors  = kids.filter(c => c.minor);
  const w       = d.will || {};
  const pr      = w.personal_representative || {};
  const altPr   = w.alternate_pr || {};
  const guard   = w.guardian || {};
  const altG    = w.alternate_guardian || {};
  const resid   = w.residuary_beneficiaries || [];
  const bequest = w.specific_bequests || [];
  const hasBequests = bequest.length > 0;
  const hasMinorGuardian = minors.length > 0 && guard.name;

  const articleNum = (base) => {
    const offset = (hasBequests ? 1 : 0);
    return ['I','II','III','IV','V','VI','VII','VIII','IX','X'][base - 1 + offset] || String(base + offset);
  };

  return [
    pDraft(), pBlank(),
    pTitle('Last Will and Testament'), pTitle('of'), pTitle(pName), pBlank(),
    pBody(`I, ${pName}, a resident of ${city}, ${county} County, State of Nevada, being of sound and disposing mind and memory, and not acting under duress, menace, fraud, or undue influence of any person whatsoever, do hereby make, publish, and declare this instrument to be my Last Will and Testament (this "Will"), and I hereby expressly revoke all former wills, codicils, and testamentary dispositions previously made by me.`),
    pBlank(),
    pArticle('Article I\nPersonal Information and Family'),
    pBody(`1.1  I was born on ${dob}, and I reside at ${addr}, ${city}, Nevada ${zip}.`),
    married
      ? pBody(`1.2  I am married to ${spouse}. All references in this Will to "my spouse" refer to ${spouse}. I make no provision herein for any other person who may claim to be my spouse.`)
      : pBody(`1.2  I am not currently married.`),
    kids.length > 0
      ? pBody(`1.3  I have ${kids.length} child${kids.length > 1 ? 'ren' : ''}: ${kids.map(c => c.name).join(', ')}. All references in this Will to "my children" include these individuals and any children born to or legally adopted by me after the execution of this Will.`)
      : pBody(`1.3  I have no children as of the date of this Will.`),
    pBlank(),
    pArticle('Article II\nPayment of Debts, Taxes, and Expenses'),
    pBody(`2.1  I direct my Personal Representative to pay all of my legally enforceable debts, last illness and funeral expenses, and the costs of administering my estate as promptly as practicable after my death.`),
    pBody(`2.2  I authorize my Personal Representative to pay all estate, inheritance, and succession taxes from my residuary estate, without apportionment among beneficiaries, unless otherwise required by Nevada law.`),
    pBlank(),
    ...(hasBequests ? [
      pArticle('Article III\nSpecific Bequests'),
      ...bequest.map((b, i) => pBody(`3.${i+1}  I give and bequeath ${bl(b.item)} to ${bl(b.recipient)}${b.relationship ? ` (${b.relationship})` : ''}, if such person survives me by thirty (30) days. If not, this bequest lapses and becomes part of my residuary estate.`)),
      pBlank(),
    ] : []),
    pArticle(`Article ${articleNum(3)}\nResiduary Estate`),
    ...(resid.length > 0
      ? [
          resid.length === 1
            ? pBody(`${articleNum(3).replace(/[^IVX]/g,'') || articleNum(3)}.1  I give, devise, and bequeath all the rest, residue, and remainder of my estate (my "residuary estate") to ${bl(resid[0].name)}${resid[0].relationship ? ` (${resid[0].relationship})` : ''}, if such person survives me by thirty (30) days.`)
            : pBody(`${articleNum(3)}.1  I give, devise, and bequeath my residuary estate to the following beneficiaries in the shares indicated, provided each survives me by thirty (30) days:`),
          ...(resid.length > 1 ? resid.map(r => new Paragraph({ indent: { left: 720 }, spacing: { before: 80, after: 80, line: 360 }, children: [new TextRun({ text: `${bl(r.name)}${r.relationship ? ` (${r.relationship})` : ''}: ${bl(r.percentage)}%`, font: FONT, size: SZ })] })) : []),
          pBody(`${articleNum(3)}.${resid.length > 1 ? '2' : '2'}  If any primary residuary beneficiary does not survive me by thirty (30) days, that share shall pass in equal shares to my then-living children, per stirpes. If I have no then-living descendants, such share passes to my heirs at law under Nevada intestate succession.`),
        ]
      : [pBody(`${articleNum(3)}.1  I give, devise, and bequeath my residuary estate to _______________ (_______________), if such person survives me by thirty (30) days. [ATTORNEY: Please specify residuary beneficiary.]`)]),
    pBlank(),
    pArticle(`Article ${articleNum(4)}\nPersonal Representative`),
    pBody(`${articleNum(4)}.1  I nominate and appoint ${bl(pr.name)} as Personal Representative of this Will, to serve without bond.`),
    ...(altPr.name ? [pBody(`${articleNum(4)}.2  If ${bl(pr.name)} is unable or unwilling to serve, I nominate ${bl(altPr.name)} as Successor Personal Representative, also without bond.`)] : []),
    pBody(`${articleNum(4)}.${altPr.name ? '3' : '2'}  My Personal Representative shall have all powers granted under the Nevada Uniform Probate Code (NRS Chapter 143 et seq.), including power to sell, lease, exchange, and otherwise manage estate assets without court order.`),
    pBlank(),
    ...(hasMinorGuardian ? [
      pArticle(`Article ${articleNum(5)}\nGuardian of Minor Children`),
      pBody(`${articleNum(5)}.1  If any of my children are minors at my death, I nominate and appoint ${bl(guard.name)} as Guardian of the person and estate of my minor children, without bond.`),
      ...(altG.name ? [pBody(`${articleNum(5)}.2  If ${bl(guard.name)} is unable or unwilling to serve, I nominate ${bl(altG.name)} as Successor Guardian.`)] : []),
      pBlank(),
    ] : []),
    pArticle(`Article ${articleNum(hasMinorGuardian ? 6 : 5)}\nGeneral Provisions`),
    pBody(`General.1  Governing Law. This Will is governed by the laws of the State of Nevada.`),
    pBody(`General.2  Survivorship. A beneficiary must survive me by thirty (30) days to receive any gift under this Will.`),
    pBody(`General.3  Partial Invalidity. If any provision is invalid, all remaining provisions continue in full effect.`),
    pBody(`General.4  No-Contest. Any person who contests this Will forfeits their interest and receives nothing from my estate.`),
    pBlank(),
    pBody('IN WITNESS WHEREOF, I execute this Last Will and Testament on the date written below at _____________________________, Nevada.', { left: true }),
    pBlank(),
    pBody('Date: ________________________', { left: true }),
    pBlank(),
    ...sigBlock(`${pName}, Testator`),
    pBlank(),
    pArticle('Witness Attestation'),
    pBody('We, the undersigned witnesses, certify that the Testator signed, published, and declared the foregoing instrument as their Last Will and Testament in our presence; that the Testator appeared to be of sound mind and free from duress; and that we, at the Testator\'s request and in the Testator\'s presence and in each other\'s presence, have subscribed our names as attesting witnesses.'),
    pBlank(),
    pBody('Witness No. 1:', { bold: true, left: true }), ...sigBlock('Signature'), ...sigBlock('Printed Name'), ...sigBlock('Address'), pBlank(),
    pBody('Witness No. 2:', { bold: true, left: true }), ...sigBlock('Signature'), ...sigBlock('Printed Name'), ...sigBlock('Address'), pBlank(),
    pArticle('Self-Proving Affidavit'),
    pBody('(Pursuant to NRS 133.050)', { center: true, italic: true }), pBlank(),
    pBody(`STATE OF NEVADA`, { bold: true, left: true }),
    pBody(`COUNTY OF ${county.toUpperCase()}`, { bold: true, left: true }), pBlank(),
    pBody(`Before me, the undersigned Notary Public, personally appeared ${pName} (Testator), and __________________________ and __________________________ (Witnesses). Being duly sworn, the Testator declared the foregoing instrument is their Last Will and Testament and that they willingly signed it as a free and voluntary act. Each Witness stated they signed as witness in the presence and at the request of the Testator and in the presence of each other.`), pBlank(),
    ...sigBlock(`${pName}, Testator`), ...sigBlock('Witness No. 1'), ...sigBlock('Witness No. 2'), pBlank(),
    pBody('Subscribed and sworn before me on __________________________.', { left: true }), pBlank(),
    ...sigBlock('Notary Public, State of Nevada'),
    pBody('My Commission Expires: _______________', { left: true }), pBlank(),
  ];
}

// ─── TRUST ────────────────────────────────────────────────────────────────────
function generateTrust(d) {
  const pName  = fullName(d.personal);
  const county = bl(d.personal?.county);
  const city   = bl(d.personal?.city);
  const t      = d.trust || {};
  const tName  = (t.trust_name && t.trust_name.trim()) ? t.trust_name : `${pName} Revocable Living Trust`;
  const succ   = t.successor_trustee || {};
  const altS   = t.alt_successor_trustee || {};
  const distAge = t.distribution_age || '25';

  return [
    pDraft(), pBlank(),
    pTitle(tName), new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 80, after: 200 }, children: [new TextRun({ text: 'Declaration of Trust — Revocable Living Trust', font: FONT, size: 24, bold: true })] }),
    pBlank(),
    pBody(`This Declaration of Trust is made by ${pName}, a resident of ${city}, ${county} County, Nevada (the "Grantor" and initial "Trustee").`),
    pBlank(),
    pArticle('Article I\nTrust Name and Trustees'),
    pBody(`1.1  Trust Name. This trust shall be known as the "${tName}" (the "Trust").`),
    pBody(`1.2  Initial Trustee. The Grantor shall serve as sole Trustee during the Grantor's lifetime, so long as not Incapacitated.`),
    pBody(`1.3  Successor Trustee. Upon the Grantor's death, Incapacity, or resignation, ${bl(succ.name)} shall serve as Successor Trustee, without bond.`),
    ...(altS.name ? [pBody(`1.4  Alternate Successor Trustee. If ${bl(succ.name)} is unable or unwilling to serve, ${bl(altS.name)} shall serve as Alternate Successor Trustee, also without bond.`)] : []),
    pBlank(),
    pArticle('Article II\nTrust Property'),
    pBody(`2.1  The Grantor hereby transfers to the Trustee all property described in Schedule A attached hereto. Additional property may be added at any time.`),
    pBody(`2.2  The Grantor's Last Will and Testament may direct that property be "poured over" into this Trust at death and shall be governed by this Agreement as then amended.`),
    pBlank(),
    pArticle('Article III\nRevocability and Amendment'),
    pBody(`3.1  During the Grantor's lifetime, this Trust is fully revocable and amendable by written instrument delivered to the Trustee.`),
    pBody(`3.2  Upon the Grantor's death, this Trust becomes irrevocable.`),
    pBlank(),
    pArticle('Article IV\nTrustee Powers'),
    pBody(`4.1  The Trustee shall have all powers necessary to administer the Trust, including: retaining trust property; selling, leasing, or exchanging assets; investing trust assets; borrowing and encumbering property; collecting income; employing advisors; and distributing assets in cash or in kind.`),
    pBlank(),
    pArticle('Article V\nDistributions During Grantor\'s Lifetime'),
    pBody(`5.1  While the Grantor is not Incapacitated, the Trustee shall distribute all net income and such principal as the Grantor requests.`),
    pBody(`5.2  If the Grantor becomes Incapacitated, the Trustee shall use income and principal as needed for the Grantor's health, support, and comfort.`),
    pBlank(),
    pArticle('Article VI\nDistribution at Death'),
    pBody(`6.1  After the Grantor's death, the Trustee shall pay all legally enforceable debts, expenses of last illness, funeral costs, and administration costs as directed by the Grantor's Personal Representative.`),
    pBody(`6.2  [ATTORNEY: Insert distribution instructions — per stirpes to children, specific percentages among beneficiaries, in trust for minors until age ${distAge}, or other scheme.]`, { italic: true }),
    pBody(`6.3  Minors' Trust. If any beneficiary is under age ${distAge} at distribution, the Trustee shall hold that share in trust until such beneficiary attains age ${distAge}, then distribute outright.`),
    ...(t.special_provisions ? [pBlank(), pBody(`6.4  Special Provisions. ${t.special_provisions}`)] : []),
    pBlank(),
    pArticle('Article VII\nSuccessor Trustee; Incapacity'),
    pBody(`7.1  "Incapacity" means the Grantor's inability to manage financial affairs as certified in writing by two licensed physicians, or adjudicated incompetence by a court of competent jurisdiction.`),
    pBody(`7.2  Any Trustee may resign by written notice delivered to the Grantor (if living) or to the adult beneficiaries then entitled to distributions.`),
    pBlank(),
    pArticle('Article VIII\nSpendthrift and No-Contest'),
    pBody(`8.1  Spendthrift. No beneficiary may assign, transfer, or encumber any trust interest before distribution. Such interests shall not be subject to creditors' claims.`),
    pBody(`8.2  No-Contest. Any beneficiary who contests this Trust forfeits all benefits hereunder.`),
    pBlank(),
    pArticle('Article IX\nGoverning Law'),
    pBody(`9.1  This Trust is governed by the laws of the State of Nevada (NRS Chapter 163 et seq.).`),
    pBlank(),
    pBody('IN WITNESS WHEREOF, the Grantor has executed this Declaration of Trust as of the date written below.', { left: true }), pBlank(),
    pBody('Date: ________________________', { left: true }), pBlank(),
    ...sigBlock(`${pName}, Grantor and Trustee`), pBlank(),
    ...notaryBlock(county),
    pBody('SCHEDULE A — TRUST PROPERTY', { bold: true, center: true }),
    pBody('Property Initially Transferred to the Trust', { center: true }), pBlank(),
    ...((d.assets?.real_property || []).map(p => pBody(`Real Property: ${bl(p.address)} (${bl(p.ownership)})`, { indent: true }))),
    ...(d.assets?.financial ? [pBody(`Financial Accounts: ${d.assets.financial}`, { indent: true })] : [pBody('[List financial accounts here]', { indent: true, italic: true })]),
    pBlank(),
  ];
}

// ─── POA ──────────────────────────────────────────────────────────────────────
function generatePOA(d) {
  const pName   = fullName(d.personal);
  const county  = bl(d.personal?.county);
  const city    = bl(d.personal?.city);
  const poa     = d.poa || {};
  const agent   = poa.agent || {};
  const altAg   = poa.alt_agent || {};
  const powers  = poa.powers || [];
  const immediate = poa.effective !== 'springing';

  const powerDescriptions = {
    banking:     'Banking and Financial Transactions — manage checking, savings, and other financial accounts; make deposits and withdrawals; access safe deposit boxes.',
    real_estate: 'Real Estate — buy, sell, lease, manage, mortgage, or otherwise deal with real property; execute deeds and related instruments.',
    investments: 'Investment Management — manage investment accounts; buy and sell securities; engage brokers and advisors.',
    taxes:       'Tax Matters — prepare, sign, and file federal and state tax returns; respond to tax authority inquiries; contest assessments.',
    legal:       'Legal Proceedings — commence, defend, settle, or abandon legal actions; retain counsel; execute releases and settlements.',
    business:    'Business Operations — manage business interests; enter contracts; hire and discharge employees.',
    gifts:       'Gift Giving — make gifts of the Principal\'s property, subject to NRS 162A.410 and applicable gift tax limits.',
  };

  return [
    pDraft(), pBlank(),
    pTitle('Nevada Durable Power of Attorney'), new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 80, after: 200 }, children: [new TextRun({ text: '(NRS Chapter 162A)', font: FONT, size: 22, italics: true })] }),
    pBlank(),
    pBody(`NOTICE: A durable power of attorney is an important legal document. By signing, you authorize another person to act for you. Before signing, you should know: your agent has no duty to act unless you and your agent agree otherwise in writing. This document gives your agent broad powers over your property. This power of attorney may be revoked by you at any time you have capacity. This power of attorney is automatically revoked at your death.`, { italic: true }),
    pBlank(),
    pBody(`I, ${pName}, a resident of ${city}, ${county} County, Nevada (the "Principal"), hereby appoint ${bl(agent.name)}, residing at ${bl(agent.address)} (the "Agent"), as my attorney-in-fact to act in my name, place, and stead.`),
    pBlank(),
    pArticle('Article I\nDurability'),
    pBody(`1.1  This Power of Attorney shall NOT be affected by the subsequent disability or incapacity of the Principal. This is a DURABLE Power of Attorney pursuant to NRS 162A.200.`),
    pBody(`1.2  Effective Date. This Power of Attorney is${immediate ? ' effective immediately upon execution.' : ' a SPRINGING Power of Attorney and becomes effective only upon the Principal\'s incapacity, certified in writing by two (2) licensed physicians.'}`),
    pBlank(),
    pArticle('Article II\nGrant of Powers'),
    pBody(`2.1  The Principal grants the Agent the following powers:`),
    pBlank(),
    ...(powers.length > 0
      ? powers.filter(p => powerDescriptions[p]).map(p => new Paragraph({ indent: { left: 720 }, spacing: { before: 100, after: 100, line: 360 }, children: [new TextRun({ text: `\u25a1  ${powerDescriptions[p]}`, font: FONT, size: SZ })] }))
      : [pBody('[ATTORNEY: Specify powers to be granted.]', { italic: true, indent: true })]),
    pBlank(),
    pBody(`2.2  The Agent is also authorized to execute, acknowledge, and deliver all instruments and take all actions reasonably necessary to exercise the foregoing powers.`),
    pBlank(),
    pArticle('Article III\nAlternate Agent'),
    altAg.name
      ? pBody(`3.1  If ${bl(agent.name)} is unable or unwilling to act, I appoint ${bl(altAg.name)}, residing at ${bl(altAg.address)}, as Alternate Agent with all powers granted herein.`)
      : pBody(`3.1  No alternate agent has been designated. [ATTORNEY: Consider designating an alternate agent.]`, { italic: true }),
    pBlank(),
    pArticle('Article IV\nLimitations and Fiduciary Duty'),
    pBody(`4.1  The Agent shall act in a fiduciary capacity and in the best interests of the Principal at all times.`),
    pBody(`4.2  Third parties dealing with the Agent in good faith may rely on this Power of Attorney consistent with NRS 162A.640.`),
    pBlank(),
    pArticle('Article V\nRevocation and Termination'),
    pBody(`5.1  This Power of Attorney may be revoked by the Principal at any time while the Principal has capacity, by written instrument delivered to the Agent. Revocation is effective only upon actual notice to the Agent and relevant third parties.`),
    pBody(`5.2  This Power of Attorney automatically terminates upon the death of the Principal.`),
    pBlank(),
    pArticle('Article VI\nGoverning Law'),
    pBody(`6.1  This Power of Attorney is executed pursuant to NRS Chapter 162A and governed by the laws of the State of Nevada.`),
    pBlank(),
    pBody('IN WITNESS WHEREOF, I execute this Durable Power of Attorney on the date written below at _________________________, Nevada.', { left: true }), pBlank(),
    pBody('Date: ________________________', { left: true }), pBlank(),
    ...sigBlock(`${pName}, Principal`), pBlank(),
    ...notaryBlock(county),
  ];
}

// ─── HEALTHCARE ───────────────────────────────────────────────────────────────
function generateHealthcare(d) {
  const pName  = fullName(d.personal);
  const county = bl(d.personal?.county);
  const hc     = d.healthcare || {};
  const rep    = hc.representative || {};
  const altRep = hc.alt_representative || {};

  const lifeSustText = {
    yes:            'I WANT all available life-sustaining treatment to be provided, regardless of my condition or prognosis.',
    no:             'I DO NOT WANT life-sustaining treatment if I have a terminal condition with no reasonable hope of recovery, or if I am in a persistent vegetative state.',
    representative: 'I want my Healthcare Representative to decide regarding life-sustaining treatment based on my best interests and this Directive.',
  };
  const artNutText = {
    yes:            'I WANT artificial nutrition and hydration (tube feeding, IV fluids) to be provided.',
    no:             'I DO NOT WANT artificial nutrition and hydration if I have a terminal condition with no reasonable hope of recovery, or if I am in a persistent vegetative state.',
    representative: 'I want my Healthcare Representative to decide regarding artificial nutrition and hydration.',
  };

  return [
    pDraft(), pBlank(),
    pTitle('Nevada Advance Directive for Health Care'), new Paragraph({ alignment: AlignmentType.CENTER, spacing: { before: 80, after: 200 }, children: [new TextRun({ text: '(Healthcare Power of Attorney and Living Will — NRS Chapter 449A)', font: FONT, size: 22, italics: true })] }),
    pBlank(),
    pBody(`This Advance Directive for Health Care is executed by ${pName} (the "Declarant").`),
    pBlank(),
    pArticle('Part One\nAppointment of Healthcare Representative'),
    pBody(`1.1  I hereby appoint ${bl(rep.name)}, residing at ${bl(rep.address)}, phone: ${bl(rep.phone)}, as my Healthcare Representative to make healthcare decisions for me as authorized in this Directive, pursuant to NRS 449A.433 et seq.`),
    ...(altRep.name ? [pBody(`1.2  If my primary Healthcare Representative is unable or unwilling to act, I appoint ${bl(altRep.name)}, residing at ${bl(altRep.address)}, as Alternate Healthcare Representative.`)] : []),
    pBlank(),
    pArticle('Part Two\nPowers of Healthcare Representative'),
    pBody(`2.1  My Healthcare Representative is authorized to: request, review, and receive my medical records; employ and discharge healthcare providers; authorize my admission to or discharge from any medical facility; consent to or refuse any medical care, treatment, or procedure, including measures to sustain life; authorize pain relief; and take all steps necessary to give effect to this Directive.`),
    pBlank(),
    pArticle('Part Three\nLife-Sustaining Treatment'),
    pBody(`3.1  ${lifeSustText[hc.life_sustaining] || lifeSustText.representative}`),
    pBody(`3.2  "Life-sustaining treatment" means any medical procedure that, when applied to a qualifying patient, would serve only to prolong the dying process, including mechanical ventilation, resuscitation (CPR), dialysis, and certain medications administered solely to maintain vital functions.`),
    pBlank(),
    pArticle('Part Four\nArtificial Nutrition and Hydration'),
    pBody(`4.1  ${artNutText[hc.artificial_nutrition] || artNutText.representative}`),
    pBlank(),
    pArticle('Part Five\nPain Management and Comfort Care'),
    pBody(hc.pain_management === 'aggressive'
      ? `5.1  I direct that all possible measures be taken to manage my pain and prolong my life.`
      : `5.1  I direct that I receive maximum pain relief and comfort care, even if such measures may hasten my death as a secondary effect, as permitted by NRS 449A.500.`),
    pBlank(),
    pArticle('Part Six\nOrgan and Tissue Donation'),
    pBody(
      hc.organ_donation === 'yes'     ? `6.1  I consent to donation of any and all organs and tissues that may be suitable for transplantation, therapy, research, or education.` :
      hc.organ_donation === 'specific' ? `6.1  I consent to organ and tissue donation for the following specific organs only: ${bl(hc.organ_specifics)}. I do not consent to donation beyond these specifications.` :
      `6.1  I do NOT consent to organ or tissue donation.`
    ),
    pBlank(),
    ...(hc.special_instructions ? [
      pArticle('Part Seven\nOther Instructions'),
      pBody(`7.1  Additional instructions and wishes: ${hc.special_instructions}`),
      pBlank(),
    ] : []),
    pArticle('Declarant Signature'),
    pBody(`I sign this Advance Directive freely and voluntarily, intending it to be effective immediately in all circumstances, including if I should become incapacitated.`),
    pBlank(),
    pBody('Date: ________________________', { left: true }), pBlank(),
    ...sigBlock(`${pName}, Declarant`), pBlank(),
    pArticle('Witness Attestation'),
    pBody('I declare that the person who signed this Directive is personally known to me and appears to be of sound mind and free from duress. I am NOT the Healthcare Representative, NOT a healthcare provider at the Declarant\'s facility, and NOT related to the Declarant by blood, marriage, or adoption, and NOT entitled to any portion of the Declarant\'s estate.'),
    pBlank(),
    pBody('Witness No. 1:', { bold: true, left: true }), ...sigBlock('Signature'), ...sigBlock('Printed Name'), ...sigBlock('Address'), pBlank(),
    pBody('Witness No. 2:', { bold: true, left: true }), ...sigBlock('Signature'), ...sigBlock('Printed Name'), ...sigBlock('Address'), pBlank(),
    pBody('— OR IN LIEU OF TWO WITNESSES —', { bold: true, center: true }), pBlank(),
    ...notaryBlock(county),
  ];
}

// ─── Main ─────────────────────────────────────────────────────────────────────
async function main() {
  const children = [];
  if (data.documents.will) { children.push(...generateWill(data)); if (data.documents.trust || data.documents.poa || data.documents.healthcare) children.push(pBreak()); }
  if (data.documents.trust) { children.push(...generateTrust(data)); if (data.documents.poa || data.documents.healthcare) children.push(pBreak()); }
  if (data.documents.poa) { children.push(...generatePOA(data)); if (data.documents.healthcare) children.push(pBreak()); }
  if (data.documents.healthcare) { children.push(...generateHealthcare(data)); }

  const pName = fullName(data.personal);
  const today = new Date().toLocaleDateString('en-US', { year: 'numeric', month: 'long', day: 'numeric' });

  const doc = new Document({
    styles: {
      default: { document: { run: { font: FONT, size: SZ } } },
      paragraphStyles: [
        { id: 'Heading1', name: 'Heading 1', basedOn: 'Normal', next: 'Normal', run: { size: 32, bold: true, font: FONT, color: '000000' }, paragraph: { spacing: { before: 200, after: 80 }, outlineLevel: 0 } },
        { id: 'Heading2', name: 'Heading 2', basedOn: 'Normal', next: 'Normal', run: { size: 28, bold: true, font: FONT, color: '000000' }, paragraph: { spacing: { before: 180, after: 100 }, outlineLevel: 1 } },
      ],
    },
    sections: [{
      properties: { page: { size: { width: 12240, height: 15840 }, margin: { top: 1440, right: 1440, bottom: 1440, left: 1440 } } },
      footers: {
        default: new Footer({ children: [new Paragraph({ alignment: AlignmentType.CENTER, children: [
          new TextRun({ text: `${pName} — Estate Planning Documents — ${today} — DRAFT     Page `, font: FONT, size: 16, color: '888888' }),
          new TextRun({ children: [PageNumber.CURRENT], font: FONT, size: 16, color: '888888' }),
        ] })] }),
      },
      children,
    }],
  });

  const buffer = await Packer.toBuffer(doc);
  fs.writeFileSync(outputPath, buffer);
  console.log(`✓ Document written to: ${outputPath}`);
}

main().catch(err => { console.error('Error:', err); process.exit(1); });
