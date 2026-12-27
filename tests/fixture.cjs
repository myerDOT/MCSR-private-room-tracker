// Fully synthetic. Timeline events arrive in reverse order and may repeat.
const uuid = 'a'.repeat(32),
  opponent = 'b'.repeat(32);
const events = [
  'story.enter_the_nether',
  'nether.find_bastion',
  'nether.find_fortress',
  'projectelo.timeline.blind_travel',
  'story.follow_ender_eye',
  'story.enter_the_end',
];
module.exports = {
  id: 100,
  season: 12,
  type: 3,
  date: 1780000000,
  seed: { overworld: 'VILLAGE', nether: 'BRIDGE' },
  players: [{ uuid }, { uuid: opponent }],
  completions: [{ uuid, time: 475252 }],
  timelines: [
    ...events.map((type, i) => ({ uuid, type, time: (i + 1) * 60000 })),
    { uuid: opponent, type: events[0], time: 10 },
    { uuid, type: events[2], time: 195000 },
  ].reverse(),
};
