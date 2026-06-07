const {
  Document, Packer, Paragraph, TextRun, Table, TableRow, TableCell,
  BorderStyle, WidthType, VerticalAlign, AlignmentType, ShadingType,
} = require('docx');

const FONT = 'Montserrat';
const FONT_FALLBACK = 'Times New Roman';
const BLACK = '000000';
const LIGHT_GRAY = 'F2F2F2';

// ── Border helpers ────────────────────────────────────────────────────────────
const solidBorder = (sz = 8) => ({ style: BorderStyle.SINGLE, size: sz, color: BLACK });
const dashedBorder = () => ({ style: BorderStyle.DASHED, size: 8, color: BLACK });
const cellMar = { top: 100, bottom: 100, left: 100, right: 100 };

// ── Text helpers ──────────────────────────────────────────────────────────────
function run(text, opts = {}) {
  return new TextRun({
    text: String(text == null ? '' : text),
    font: { name: FONT, eastAsia: FONT_FALLBACK },
    color: BLACK,
    size: opts.size || 22,
    bold: opts.bold || false,
    italics: opts.italics || false,
  });
}

function para(children, opts = {}) {
  return new Paragraph({
    children: Array.isArray(children) ? children : [children],
    spacing: { after: opts.after !== undefined ? opts.after : 0, line: 240, lineRule: 'auto' },
    alignment: opts.align || AlignmentType.LEFT,
  });
}

function textParas(text, opts = {}) {
  if (!text) return [para(run(''))];
  return String(text).split('\n').map(line =>
    para(run(line, opts))
  );
}

// ── Cell helpers ──────────────────────────────────────────────────────────────
function labelCell(text, opts = {}) {
  return new TableCell({
    width: { size: 3832, type: WidthType.DXA },
    borders: {
      top: opts.topBorder || solidBorder(8),
      bottom: solidBorder(8),
      left: solidBorder(12),
      right: dashedBorder(),
    },
    margins: cellMar,
    verticalAlign: VerticalAlign.TOP,
    children: [para(run(text, { bold: true, italics: true, size: 22 }))],
  });
}

function contentCell(paragraphs, opts = {}) {
  return new TableCell({
    width: { size: 7110, type: WidthType.DXA },
    borders: {
      top: opts.topBorder || solidBorder(8),
      bottom: solidBorder(8),
      left: dashedBorder(),
      right: solidBorder(12),
    },
    margins: cellMar,
    verticalAlign: VerticalAlign.TOP,
    children: Array.isArray(paragraphs) ? paragraphs : [paragraphs],
  });
}

function dataRow(label, paragraphs, opts = {}) {
  return new TableRow({
    children: [labelCell(label, opts), contentCell(paragraphs, opts)],
  });
}

function sectionHeaderRow(title, description) {
  return new TableRow({
    children: [
      new TableCell({
        width: { size: 3832, type: WidthType.DXA },
        borders: {
          top: solidBorder(12), bottom: solidBorder(8),
          left: solidBorder(12), right: dashedBorder(),
        },
        margins: cellMar,
        shading: { fill: LIGHT_GRAY, type: ShadingType.CLEAR },
        children: [para(run(title, { bold: true, size: 32 }))],
      }),
      new TableCell({
        width: { size: 7110, type: WidthType.DXA },
        borders: {
          top: solidBorder(12), bottom: solidBorder(8),
          left: dashedBorder(), right: solidBorder(12),
        },
        margins: cellMar,
        shading: { fill: LIGHT_GRAY, type: ShadingType.CLEAR },
        children: textParas(description, { italics: true, size: 20 }),
      }),
    ],
  });
}

// ── Content builders ──────────────────────────────────────────────────────────
function buildHeaderTable(h, L, W) {
  const rows = [
    ['Lesson Title', h.lesson_title || ''],
    ['Learning Area/s', `Grade ${h.grade_level || ''} - ${h.subject || ''}`],
    ['Name of Teacher/s', h.teacher_name || ''],
    ['Grade Level and Section', `Grade ${h.grade_level || ''} - ${h.section || ''}`],
    ['No. of Sessions', String((L.sessions || []).length)],
    ['References', `DepEd MATATAG Curriculum Guide - ${h.subject || ''} Grade ${h.grade_level || ''}\nLearners Module (LM), Teachers Guide (TG)`],
    ['Declaration of AI use', W.declaration_of_ai_use || 'Generated with Vizta Systems (viztasystems.com).'],
  ];

  return new Table({
    width: { size: 10942, type: WidthType.DXA },
    columnWidths: [3832, 7110],
    rows: rows.map((r, i) => new TableRow({
      children: [
        new TableCell({
          width: { size: 3832, type: WidthType.DXA },
          borders: {
            top: i === 0 ? solidBorder(12) : solidBorder(8),
            bottom: solidBorder(8),
            left: solidBorder(12),
            right: dashedBorder(),
          },
          margins: cellMar,
          verticalAlign: VerticalAlign.TOP,
          children: [para(run(r[0], { bold: true, italics: true, size: 22 }))],
        }),
        new TableCell({
          width: { size: 7110, type: WidthType.DXA },
          borders: {
            top: i === 0 ? solidBorder(12) : solidBorder(8),
            bottom: solidBorder(8),
            left: dashedBorder(),
            right: solidBorder(12),
          },
          margins: cellMar,
          verticalAlign: VerticalAlign.TOP,
          children: textParas(r[1], { size: 22 }),
        }),
      ],
    })),
  });
}

function buildPreLessonParas(sessions) {
  const ps = [];
  sessions.forEach((s, idx) => {
    if (idx > 0) ps.push(para(run('')));
    ps.push(para(run(`[${s.day || ''} — ${s.topic || ''}]`, { bold: true, size: 22 })));
    ps.push(...textParas((s.pre_lesson && s.pre_lesson.activity) || '', { size: 22 }));
  });
  return ps;
}

function buildSessionParas(sessions) {
  const ps = [];
  sessions.forEach((s, idx) => {
    if (idx > 0) ps.push(para(run('— — —', { size: 18 })));
    ps.push(para(run(`SESSION ${s.session_number || (idx + 1)}: ${s.day || ''} — ${s.topic || ''}`, { bold: true, size: 22 })));
    ps.push(para(run('')));

    ps.push(para(run(`I DO (${(s.i_do && s.i_do.duration_minutes) || ''}  min):`, { bold: true, size: 22 })));
    ps.push(...textParas((s.i_do && s.i_do.activity) || '', { size: 22 }));
    if (s.i_do && s.i_do.key_points && s.i_do.key_points.length) {
      ps.push(para(run('Key Points: ' + s.i_do.key_points.join(' | '), { italics: true, size: 20 })));
    }
    ps.push(para(run('')));

    ps.push(para(run(`WE DO (${(s.we_do && s.we_do.duration_minutes) || ''} min):`, { bold: true, size: 22 })));
    ps.push(...textParas((s.we_do && s.we_do.activity) || '', { size: 22 }));
    if (s.we_do && s.we_do.grouping) {
      ps.push(para(run(`Grouping: ${s.we_do.grouping}`, { italics: true, size: 20 })));
    }
    ps.push(para(run('')));

    ps.push(para(run(`YOU DO (${(s.you_do && s.you_do.duration_minutes) || ''} min):`, { bold: true, size: 22 })));
    ps.push(...textParas((s.you_do && s.you_do.activity) || '', { size: 22 }));
    ps.push(para(run('')));

    ps.push(para(run(`WRAP-UP (${(s.wrap_up && s.wrap_up.duration_minutes) || ''} min):`, { bold: true, size: 22 })));
    ps.push(...textParas((s.wrap_up && s.wrap_up.activity) || '', { size: 22 }));
    ps.push(para(run('')));
  });
  return ps;
}

function buildResourcesParas(sessions) {
  const all = {};
  sessions.forEach(s => (s.learning_resources || []).forEach(r => { all[r] = true; }));
  return Object.keys(all).map(r => para(run(`• ${r}`, { size: 22 })));
}

function buildIntegrationParas(sessions) {
  return sessions.map((s, i) =>
    para(run(`Session ${i + 1}: ${s.integration || 'N/A'}`, { size: 22 }))
  );
}

function buildAssessmentParas(fa) {
  const ps = [];
  ps.push(para(run(`Type: ${fa.type || ''}`, { bold: true, size: 22 })));
  ps.push(para(run(`Duration: ${fa.duration_minutes || 10} minutes`, { size: 22 })));
  ps.push(para(run('')));
  (fa.core_items || []).forEach(item => {
    ps.push(para(run(`${item.item_number}. ${item.question}`, { size: 22 })));
    ps.push(para(run(`   Answer: ${item.answer_key}`, { italics: true, size: 22 })));
    ps.push(para(run('')));
  });
  if (fa.hots_item) {
    ps.push(para(run(`HOTS (${fa.hots_item.bloom_level || ''}):`, { bold: true, size: 22 })));
    ps.push(...textParas(fa.hots_item.question || '', { size: 22 }));
    ps.push(para(run('Expected Response:', { bold: true, italics: true, size: 22 })));
    ps.push(...textParas(fa.hots_item.expected_response || '', { italics: true, size: 22 }));
    ps.push(para(run('')));
  }
  ps.push(para(run('Accommodations:', { bold: true, size: 22 })));
  ps.push(para(run(`Struggling Learners: ${(fa.accommodations && fa.accommodations.struggling_learners) || ''}`, { size: 22 })));
  ps.push(para(run(`Advanced Learners: ${(fa.accommodations && fa.accommodations.advanced_learners) || ''}`, { size: 22 })));
  ps.push(para(run('')));
  ps.push(para(run(`Teacher Action: ${fa.teacher_action || ''}`, { italics: true, size: 22 })));
  return ps;
}

function buildWaysForwardParas(el, opportunities) {
  const ps = [];
  ps.push(para(run(`Type: ${el.type || ''}`, { bold: true, size: 22 })));
  ps.push(para(run('')));
  ps.push(...textParas(el.activity || '', { size: 22 }));
  ps.push(para(run('')));
  ps.push(para(run('Instructions:', { bold: true, size: 22 })));
  ps.push(...textParas(el.instructions || '', { size: 22 }));
  ps.push(para(run('')));
  ps.push(para(run(`Connection to Objectives: ${el.connection_to_objectives || ''}`, { italics: true, size: 22 })));
  if (opportunities && opportunities.length) {
    ps.push(para(run('')));
    ps.push(para(run('Additional Opportunities:', { bold: true, size: 22 })));
    opportunities.forEach(o => {
      ps.push(para(run(`[${o.target_learners || ''}] ${o.opportunity || ''}: ${o.description || ''}`, { size: 22 })));
      ps.push(para(run('')));
    });
  }
  return ps;
}

function buildIlawTable(h, I, L, A, W) {
  const sessions = L.sessions || [];
  const fa = A.formative_assessment || {};
  const el = A.extended_learning || {};

  return new Table({
    width: { size: 10942, type: WidthType.DXA },
    columnWidths: [3832, 7110],
    rows: [
      // INTENTIONS
      sectionHeaderRow('Intentions',
        "Meaningful learning experiences are anchored in how we frame them. Start by deciding what you want learners to master by the end of the lesson – keep it clear and simple. Remember: Understanding your learners' evolving context and designing around it ensure that your lessons connect with and are relevant to them."),
      dataRow('Learning Competency and Curriculum Standards:',
        textParas([
          `Content Standard: ${I.content_standard || ''}`,
          '',
          `Performance Standard: ${I.performance_standard || ''}`,
          '',
          `Bloom's Level: ${I.blooms_level || ''}`,
          '',
          `Competency Code: ${h.competency_code || ''}`,
        ].join('\n'), { size: 22 })
      ),
      dataRow('Learning Objectives:',
        textParas((I.learning_objectives || []).map((o, i) => `${i + 1}. ${o}`).join('\n'), { size: 22 })
      ),
      dataRow('Learner Context:',
        textParas([
          `Strengths: ${(I.learner_context && I.learner_context.strengths) || ''}`,
          '',
          `Interests: ${(I.learner_context && I.learner_context.interests) || ''}`,
          '',
          `Barriers: ${(I.learner_context && I.learner_context.barriers) || ''}`,
        ].join('\n'), { size: 22 })
      ),

      // LEARNING EXPERIENCE
      sectionHeaderRow('Learning Experience',
        'A learning experience is like a thoughtfully designed journey. Each activity and interaction builds towards meaningful understanding and growth. Identify activities and interactions to help learners gain knowledge, skills, or understanding in a purposeful way.'),
      dataRow('Pre-Lesson:', buildPreLessonParas(sessions)),
      dataRow('Flow:', buildSessionParas(sessions)),
      dataRow('Learning Resources:', buildResourcesParas(sessions)),
      dataRow('Opportunities for integration:', buildIntegrationParas(sessions)),

      // ASSESSMENT
      sectionHeaderRow('Assessment',
        'Assessments reveal what learners have gained and what they still need help with. These are helpful in providing you with information to guide your future instruction throughout the entire session.'),
      dataRow('Formative Assessment:', buildAssessmentParas(fa)),

      // WAYS FORWARD
      sectionHeaderRow('Ways Forward',
        'Meaningful learning can also happen beyond the classroom – for both the learners and the teacher. Pause and reflect on what happened today.'),
      dataRow('Extended learning opportunities:', buildWaysForwardParas(el, W.extended_learning_opportunities || [])),
      dataRow('Reflections:', [
        para(run('What worked:', { bold: true, size: 22 })),
        para(run('')), para(run('')),
        para(run('What to improve:', { bold: true, size: 22 })),
        para(run('')), para(run('')),
        para(run('Follow-up actions:', { bold: true, size: 22 })),
        para(run('')),
      ]),
    ],
  });
}

function buildCheckedByTable() {
  return new Table({
    width: { size: 10942, type: WidthType.DXA },
    columnWidths: [5471, 5471],
    rows: [
      new TableRow({
        children: [
          new TableCell({
            width: { size: 5471, type: WidthType.DXA },
            borders: { top: solidBorder(8), bottom: solidBorder(8), left: solidBorder(12), right: dashedBorder() },
            margins: cellMar,
            children: [
              para(run('Prepared by:', { bold: true, size: 22 })),
              para(run('')), para(run('')),
              para(run('________________________________', { size: 22 })),
              para(run('Teacher', { size: 20 })),
            ],
          }),
          new TableCell({
            width: { size: 5471, type: WidthType.DXA },
            borders: { top: solidBorder(8), bottom: solidBorder(8), left: dashedBorder(), right: solidBorder(12) },
            margins: cellMar,
            children: [
              para(run('Reviewed & Checked by:', { bold: true, size: 22 })),
              para(run('')), para(run('')),
              para(run('________________________________', { size: 22 })),
              para(run('School Principal', { size: 20 })),
            ],
          }),
        ],
      }),
    ],
  });
}

function buildRubricTable() {
  const items = [
    'Intentions are clearly stated, with appropriate learning competencies articulated.',
    'Intentions are evident across all sections, there is coherence.',
    'Learning experience is clear – another teacher can implement this lesson without additional explanation.',
    'Learning experience is well-designed, with intentionally embedded Learning Design Principles.',
    'Learning experience maximizes available opportunities for integration.',
    'Learning experience is inclusive, provides opportunities to support learners with disabilities, barriers, and unique contexts.',
    'Assessment strategies are integrated throughout the session to see learners\' progress or if they need support.',
    'Assessment strategies generate evidence if learning is successful.',
    'The following interventions are actionable, providing ways to extend or adjust learning based on reflections.',
  ];

  const headerRow = new TableRow({
    children: [
      new TableCell({
        width: { size: 6000, type: WidthType.DXA },
        borders: { top: solidBorder(8), bottom: solidBorder(8), left: solidBorder(8), right: solidBorder(8) },
        margins: cellMar,
        shading: { fill: LIGHT_GRAY, type: ShadingType.CLEAR },
        children: [para(run('I can say that in my lesson plan…', { bold: true, size: 20 }))],
      }),
      new TableCell({
        width: { size: 800, type: WidthType.DXA },
        borders: { top: solidBorder(8), bottom: solidBorder(8), left: solidBorder(8), right: solidBorder(8) },
        margins: cellMar,
        shading: { fill: LIGHT_GRAY, type: ShadingType.CLEAR },
        children: [para(run('Yes', { bold: true, size: 20 }), { align: AlignmentType.CENTER })],
      }),
      new TableCell({
        width: { size: 1200, type: WidthType.DXA },
        borders: { top: solidBorder(8), bottom: solidBorder(8), left: solidBorder(8), right: solidBorder(8) },
        margins: cellMar,
        shading: { fill: LIGHT_GRAY, type: ShadingType.CLEAR },
        children: [para(run('Not Yet', { bold: true, size: 20 }), { align: AlignmentType.CENTER })],
      }),
      new TableCell({
        width: { size: 2942, type: WidthType.DXA },
        borders: { top: solidBorder(8), bottom: solidBorder(8), left: solidBorder(8), right: solidBorder(8) },
        margins: cellMar,
        shading: { fill: LIGHT_GRAY, type: ShadingType.CLEAR },
        children: [para(run('Why? / What will make it better?', { bold: true, size: 20 }))],
      }),
    ],
  });

  const dataRows = items.map(item => new TableRow({
    children: [
      new TableCell({
        width: { size: 6000, type: WidthType.DXA },
        borders: { top: solidBorder(8), bottom: solidBorder(8), left: solidBorder(8), right: solidBorder(8) },
        margins: cellMar,
        children: [para(run(item, { size: 20 }))],
      }),
      new TableCell({
        width: { size: 800, type: WidthType.DXA },
        borders: { top: solidBorder(8), bottom: solidBorder(8), left: solidBorder(8), right: solidBorder(8) },
        margins: cellMar,
        children: [para(run(''))],
      }),
      new TableCell({
        width: { size: 1200, type: WidthType.DXA },
        borders: { top: solidBorder(8), bottom: solidBorder(8), left: solidBorder(8), right: solidBorder(8) },
        margins: cellMar,
        children: [para(run(''))],
      }),
      new TableCell({
        width: { size: 2942, type: WidthType.DXA },
        borders: { top: solidBorder(8), bottom: solidBorder(8), left: solidBorder(8), right: solidBorder(8) },
        margins: cellMar,
        children: [para(run(''))],
      }),
    ],
  }));

  return new Table({
    width: { size: 10942, type: WidthType.DXA },
    columnWidths: [6000, 800, 1200, 2942],
    rows: [headerRow, ...dataRows],
  });
}

function buildNotesTable() {
  return new Table({
    width: { size: 10942, type: WidthType.DXA },
    columnWidths: [10942],
    rows: [
      new TableRow({
        children: [
          new TableCell({
            width: { size: 10942, type: WidthType.DXA },
            borders: { top: solidBorder(8), bottom: solidBorder(8), left: solidBorder(8), right: solidBorder(8) },
            margins: { top: 100, bottom: 300, left: 100, right: 100 },
            children: [para(run('Notes for my instructional coaching session:', { bold: true, size: 20 }))],
          }),
        ],
      }),
    ],
  });
}

// ── Main export ───────────────────────────────────────────────────────────────
async function buildIlawDocx(data) {
  const h = data.header || {};
  const I = data.I_intentions || {};
  const L = data.L_learning_experiences || {};
  const A = data.A_assessment || {};
  const W = data.W_ways_forward || {};

  const doc = new Document({
    sections: [{
      properties: {
        page: {
          size: { width: 12240, height: 15840 },
          margin: { top: 720, right: 720, bottom: 720, left: 720 },
        },
      },
      children: [
        // Letterhead
        para(run('Republic of the Philippines', { bold: true, size: 24 }), { align: AlignmentType.CENTER }),
        para(run('Department of Education', { bold: true, size: 24 }), { align: AlignmentType.CENTER }),
        para(run('Region X - Northern Mindanao', { bold: true, size: 24 }), { align: AlignmentType.CENTER }),
        para(run('Division of Malaybalay City', { size: 22 }), { align: AlignmentType.CENTER }),
        para(run('')),
        para(run('LESSON PLAN', { bold: true, size: 28 }), { align: AlignmentType.CENTER }),
        para(run('')),

        // Header info table
        buildHeaderTable(h, L, W),
        para(run('')),

        // ILAW sections
        buildIlawTable(h, I, L, A, W),
        para(run('')),

        // Signature block
        buildCheckedByTable(),
        para(run('')),

        // Rubric
        para(run('RUBRIC FOR LESSON PLANNING SELF-CHECK AND/OR PEER COACHING', { bold: true, size: 22 }), { align: AlignmentType.CENTER }),
        para(run('')),
        buildRubricTable(),
        para(run('')),

        // Notes
        buildNotesTable(),
      ],
    }],
  });

  return await Packer.toBuffer(doc);
}

module.exports = { buildIlawDocx };
