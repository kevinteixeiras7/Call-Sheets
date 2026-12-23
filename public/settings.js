// Studio facts that WorkBook does not hold. Fill these once and every call sheet uses them.
export const SETTINGS = {
  // All shoots are at Unit 16.
  address: 'Seventy7, Unit 16 The Piper Building, Peterborough Road, London SW6 3EF',
  nearestPolice: 'Hammersmith Police Station', // editable on each sheet if a shoot is elsewhere
  productionEmail: 'Production_ldn@seventy7group.com',
  defaultCall: '9.00 am', // used when WorkBook tasks have no start time
  lunchTime: '1pm',
  wrapText: 'Shooting finished between 5-5.15pm to allow time for processing and packing up.',
  // Shoot day template. Times move with the crew call time (this list assumes a 9.00 am call).
  schedule: [
    ['8.30 am', 'Studio open, crew arriving and pack in'], ['9.00 am', 'Set up, model in HMU'], ['10.00 am', 'Test lighting + HMU'], ['10.15 am', 'Shoot'],
    ['1.00 pm', 'Lunch'], ['2.00 pm', 'Touch ups'], ['2.15 pm', 'Shoot'], ['5.15 pm', 'Wrap - processing and pack out'], ['5.30 pm', 'Clear studio']
  ],
  // Schedule used when no talent is booked (stills / still life days).
  scheduleNoTalent: [
    ['8.30 am', 'Studio open, crew arriving and pack in'], ['9.00 am', 'Set up'], ['9.30 am', 'Test lighting'], ['9.45 am', 'Shoot'],
    ['1.00 pm', 'Lunch'], ['2.00 pm', 'Shoot'], ['5.15 pm', 'Wrap - processing and pack out'], ['5.30 pm', 'Clear studio']
  ]
};
