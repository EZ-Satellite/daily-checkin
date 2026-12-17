// How each spreadsheet column appears in the app.
// Keys are the header text in the sheet's header row. Any column not listed
// here still shows up automatically: columns after "Comments" become daily
// doses, anything else goes under "Other".
window.FIELD_DEFS = {
  groups: [
    { id: 'body', title: 'Body' },
    { id: 'vitals', title: 'Vitals' },
    { id: 'day', title: 'Training & notes' },
    { id: 'doses', title: 'Daily doses', carryForward: true },
    { id: 'other', title: 'Other' },
  ],
  fields: {
    'WT AM': { group: 'body', type: 'number', label: 'Weight AM', unit: 'lb', decimals: true },
    'WT PM': { group: 'body', type: 'number', label: 'Weight PM', unit: 'lb', decimals: true },
    'HR': { group: 'body', type: 'number', label: 'Heart rate', unit: 'bpm' },
    'Sleep': { group: 'body', type: 'number', label: 'Sleep', unit: 'hrs', decimals: true },
    'BP AM': { group: 'vitals', type: 'bp', label: 'Blood pressure AM' },
    'BP PM': { group: 'vitals', type: 'bp', label: 'Blood pressure PM' },
    'BG AM': { group: 'vitals', type: 'number', label: 'Glucose AM', unit: 'mg/dL' },
    'BG PM': { group: 'vitals', type: 'number', label: 'Glucose PM', unit: 'mg/dL' },
    'Menu': { group: 'day', type: 'choice', label: 'Menu' },
    'Training': { group: 'day', type: 'choice', label: 'Training' },
    'Cardio': { group: 'day', type: 'text', label: 'Cardio', suggest: true },
    'Posing': { group: 'day', type: 'text', label: 'Posing', suggest: true },
    'Comments': { group: 'day', type: 'textarea', label: 'Comments' },
  },
  afterCommentsDefault: { group: 'doses', type: 'number', decimals: true },
  otherDefault: { group: 'other', type: 'text' },
};
