
function makeSnapshot_(answers) {
  return {
    club: String(getField_(answers, CONFIG.FIELDS.CLUB)),
    title: String(getField_(answers, CONFIG.FIELDS.TITLE)),
    date: formatValue_(
      getField_(answers, CONFIG.FIELDS.DATE)
    ),
    start: formatValue_(
      getField_(answers, CONFIG.FIELDS.START)
    ),
    end: '',
    venue: String(getField_(answers, CONFIG.FIELDS.VENUE)),
    link: String(getField_(answers, CONFIG.FIELDS.LINK)),
    description: String(
      getField_(answers, CONFIG.FIELDS.DESCRIPTION)
    ),
    poster: getField_(answers, CONFIG.FIELDS.POSTER),
    status: 'Scheduled'
  };
}
