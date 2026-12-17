const en = {
  camp: 'Fight camp', discipline: 'Discipline', date: 'Competition date', dateStatus: 'Date status',
  estimated: 'Estimated', confirmed: 'Confirmed', countdown: (days: number) => days === 0 ? 'Competition day' : `${days} ${days === 1 ? 'day' : 'days'} to competition`,
  confirmDate: 'Confirm this date', postpone: 'Postpone competition', postponed: 'Postponed · Awaiting date',
  holdHelp: 'Camp workouts will be put on hold. Independent training and club classes stay on the calendar.',
  revise: 'Revise postponed camp', reviseAI: 'Revise camp with AI', release: 'Apply revision and release hold',
  releaseHelp: 'Approving this revision restores the reviewed future camp workouts in the same save.',
  cancelCamp: 'Cancel camp', newPlan: 'Create a new plan', editDate: 'Edit camp and dates', pastDate: 'Previous competition date',
  dateError: 'Set a competition date within the camp. For a postponed camp, use today or a future date.',
  details: 'Camp dates and details', reflection: 'Competition reflection', result: 'Result', lesson: 'Lesson', notes: 'Reflection',
  saveReflection: 'Save reflection', review: 'Review calendar changes', apply: 'Apply calendar changes', applied: 'Calendar updated',
  independent: 'Your past prescriptions and actual logs are preserved. Independent club bookings stay on the calendar.',
  revisedPhase: 'Revised phases', previousPhases: 'Previous phases', weeklyTargets: 'Weekly targets', restDates: 'Plan rest days',
};

const bs: typeof en = {
  camp: 'Pripreme za borbu', discipline: 'Disciplina', date: 'Datum takmičenja', dateStatus: 'Status datuma',
  estimated: 'Procijenjen', confirmed: 'Potvrđen', countdown: days => days === 0 ? 'Dan takmičenja' : `${days} ${days === 1 ? 'dan' : 'dana'} do takmičenja`,
  confirmDate: 'Potvrdi ovaj datum', postpone: 'Odgodi takmičenje', postponed: 'Odgođeno · Čeka se datum',
  holdHelp: 'Treninzi iz priprema bit će na čekanju. Samostalni treninzi i klupski termini ostaju u kalendaru.',
  revise: 'Izmijeni odgođene pripreme', reviseAI: 'Izmijeni pripreme uz AI', release: 'Primijeni izmjene i ukini čekanje',
  releaseHelp: 'Odobrenje izmjene u istom koraku vraća pregledane buduće treninge iz priprema.',
  cancelCamp: 'Otkaži pripreme', newPlan: 'Napravi novi plan', editDate: 'Uredi pripreme i datume', pastDate: 'Prethodni datum takmičenja',
  dateError: 'Odaberi datum takmičenja unutar priprema. Za odgođene pripreme odaberi današnji ili budući datum.',
  details: 'Datumi i detalji priprema', reflection: 'Osvrt na takmičenje', result: 'Rezultat', lesson: 'Lekcija', notes: 'Osvrt',
  saveReflection: 'Sačuvaj osvrt', review: 'Pregledaj izmjene kalendara', apply: 'Primijeni izmjene kalendara', applied: 'Kalendar je ažuriran',
  independent: 'Prethodni treninzi i stvarni zapisi ostaju sačuvani. Nezavisni klupski termini ostaju u kalendaru.',
  revisedPhase: 'Izmijenjene faze', previousPhases: 'Prethodne faze', weeklyTargets: 'Sedmični ciljevi', restDates: 'Dani odmora u planu',
};

export const campCopy = { en, bs };
