/**
 * Syllabus.gs - loads the subjects and topics for PY, FYJC and SYJC into the SyllabusMaster tab.
 *
 * How to use:
 *   1. Add this file to the Apps Script project (Files > + > Script, name it Syllabus).
 *   2. Choose loadSyllabusSubjects in the function dropdown and click Run.
 *
 * A subject written as ['Subject', [topics]] gets those topics.
 * A subject written as just 'Subject' gets one general topic with the same name;
 * trainers pick it and write the details in "Subtopics covered".
 *
 * Topic IDs:  PY-01-03 = PY, subject 1, topic 3.   General topic: PY-08 = PY, subject 8.
 * Topics appear in the app's dropdown in the order written here.
 *
 * Safe to run again: rows that are already there (same TopicID) are not added twice.
 * Any other topics of these programs (for example demo topics, or the old general topic
 * of a subject that now has a topic list) are set to Inactive. Nothing is deleted, so
 * lectures saved earlier keep their topic.
 */

const SYLLABUS_SUBJECTS_ = {
  // ProgramID: [ID prefix, subjects in the order they should appear]
  PRG001: ['PY', [ // PY (A & B)
    ['Basic Computer', [
      'Revision or Exam', 'Computer', 'Windows', 'Typing Skills', 'Keyboard', 'Function of Computer',
      'Storage Device', 'Basic Application of computers', 'Cyber Law', 'Uses of computer', 'Personal Computer',
      'Computer systems', 'Introduction to Microsoft PowerPoint', 'Introduction to Microsoft Word'
    ]],
    ['Book Reading', [
      'Guided Reading', 'Storytelling', 'Analysis of Content', "Reader's Choice", 'Summarizing'
    ]],
    ['Basic Math', [
      'Revision or Exam', 'Mathematical Operations (Part 1)', 'Mathematical Operations (Part 2)',
      'Counting & Mathematical Symbols', 'Inequality', 'Percentage & Ratios', 'Place Value System',
      'Spatial Sense', 'Sign Rules', 'BODMAS', 'Introduction to book-keeping',
      'Graphical Representation of Data', 'Simple Interest', 'Discount, Profit & Loss', 'Units of Measurement'
    ]],
    ['General Knowledge', [
      'Revision or Exam', 'The World', 'India', 'Our Body', 'Maharashtra', 'Environment', 'Time',
      'Information Technology', 'Days, Months and Year'
    ]],
    ['EDP', [
      'Revision or Exam', 'Introduction to English', 'Vocabulary building', 'Nouns, Adjectives and Pronouns',
      'Verbs, Adverbs and Helping verbs', 'Subject + Verb + Object', 'Articles', 'Prepositions',
      'Do / Does and Have / Has', 'Simple Present Tense', 'Present Continuous Tense', 'Simple Past Tense',
      'Past Continuous Tense', 'Prose 1', 'Prose 2', 'Poetry 1', 'Poetry 2', 'Poetry 3'
    ]],
    ['SSC English', [
      'Revision or Exam',
      // prose
      'A lesson in life from a beggar', 'An Encounter of a special kind', 'An epitome of courage', 'Be SMART..!',
      'His First Flight', 'The boy who broke the bank', 'Unbeatable super Mom - Mary Kom', 'World Heritage',
      // poems
      "A Teenager's prayer (poem)", 'Basketful of Moonlight (poem)', 'If..... (poem)',
      'O Captain! My Captain! (poem)', 'Stopping by woods on a snowy Evening (poem)', 'The twins (poem)',
      'The world is Mine (poem)', 'You start dying slowly (poem)',
      // writing
      'Letter', 'Dialogue / Information Transfer (Verbal + Non verbal) / Language study',
      // grammar
      'Noun / Proper Noun + Common noun', 'Articles / Singular + Plural', 'Parts of speech / Three verb',
      'Types of verb / Infinitive and Gerund', 'Tenses / Voice',
      'Punctuation / Exclamatory sentence / Spotting errors',
      'Question tags / Types of sentences / use of as well as / not only.. but also..'
    ]],
    'Indian Sign Language', 'PTM', 'Psychologist Session', 'CDD', 'Guest lecture', 'Student Engagement',
    'Alumni session'
  ]],
  PRG002: ['FY', [ // FYJC (A & B) - topics to be added
    'Basic Computer', 'Book Reading', 'SP', 'EDP', 'Economics', 'English', 'IT', 'OCM',
    'Accounts', 'PTM', 'Psychologist Session', 'CDD', 'Guest lecture', 'Student Engagement',
    'Alumni session'
  ]],
  PRG003: ['SY', [ // SYJC (A & B) - topics to be added
    'Basic Computer', 'Book Reading', 'SP', 'Multimedia Design', 'EDP', 'Economics', 'English',
    'IT', 'OCM', 'Accounts', 'PTM', 'Psychologist Session', 'CDD', 'Guest lecture',
    'Student Engagement', 'Alumni session'
  ]]
};

/** All SyllabusMaster rows the lists above describe: [TopicID, ProgramID, Subject, Topic, 'Active']. */
function syllabusRows_() {
  const two = function (n) { return ('0' + n).slice(-2); };
  const rows = [];
  Object.keys(SYLLABUS_SUBJECTS_).forEach(function (pid) {
    const prefix = SYLLABUS_SUBJECTS_[pid][0];
    SYLLABUS_SUBJECTS_[pid][1].forEach(function (entry, i) {
      const subjectId = prefix + '-' + two(i + 1);
      if (typeof entry === 'string') {
        rows.push([subjectId, pid, entry, entry, 'Active']); // one general topic
      } else {
        entry[1].forEach(function (topic, j) {
          rows.push([subjectId + '-' + two(j + 1), pid, entry[0], topic, 'Active']);
        });
      }
    });
  });
  return rows;
}

function loadSyllabusSubjects() {
  requireOwnerContext_();
  const sh = getSheet_('SyllabusMaster');
  const H = APP.SHEETS.SyllabusMaster; // TopicID, ProgramID, ModuleName, TopicName, ActiveStatus
  const values = readRows_(sh, H.length);
  const rowById = new Map(values.map(function (r, i) { return [str_(r[0]).trim(), i]; }));

  const wanted = syllabusRows_();
  const wantedIds = new Set(wanted.map(function (r) { return r[0]; }));
  const toAdd = [];
  let updated = 0;
  wanted.forEach(function (w) {
    const i = rowById.get(w[0]);
    if (i === undefined) { toAdd.push(w); return; }
    // already there: make sure the name, subject and status are up to date
    const r = values[i];
    if (str_(r[1]) !== w[1] || str_(r[2]) !== w[2] || str_(r[3]) !== w[3] || str_(r[4]) !== 'Active') {
      sh.getRange(i + 2, 1, 1, H.length).setValues([w]);
      updated++;
    }
  });

  // Hide any other topics of these programs by marking them Inactive.
  let deactivated = 0;
  values.forEach(function (r, i) {
    const id = str_(r[0]).trim(), pid = str_(r[1]).trim();
    if (SYLLABUS_SUBJECTS_[pid] && !wantedIds.has(id) && str_(r[4]).trim() !== 'Inactive') {
      sh.getRange(i + 2, 5).setValue('Inactive');
      deactivated++;
    }
  });

  appendRows_(sh, toAdd);
  clearMasterCache_();

  const report = Object.keys(SYLLABUS_SUBJECTS_).map(function (pid) {
    const n = wanted.filter(function (w) { return w[1] === pid; }).length;
    return SYLLABUS_SUBJECTS_[pid][0] + ' (' + pid + '): ' + SYLLABUS_SUBJECTS_[pid][1].length + ' subjects, ' + n + ' topics';
  });
  report.push('Added ' + toAdd.length + ' row(s), updated ' + updated + ', set ' + deactivated + ' other row(s) to Inactive.');
  return report.join('\n');
}
