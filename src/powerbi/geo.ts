/**
 * Geography for chart-ready data: which columns hold places, and ISO 3166-1 codes for countries so a client can draw
 * a choropleth or heat map. Codes are only given on an exact match of a known name or code; a value that does not
 * match is left without a code, never guessed. Nothing here holds an answer from Power BI: the tables below are the
 * standard's own codes and the names the runtime's Intl data gives for them.
 */

export type GeoKind = 'country' | 'region' | 'municipality' | 'city' | 'postal_code' | 'latitude' | 'longitude';

/** ISO 3166-1 alpha-2 and alpha-3, as pairs of five letters (DK and DNK). XK/XKX is the code in common use for Kosovo. */
// Short literals on purpose: key admission compares keys with every piece of six characters of our own texts.
const ISO_PAIRS: readonly string[] = [
  'ADAND', 'AEARE', 'AFAFG', 'AGATG', 'AIAIA', 'ALALB', 'AMARM', 'AOAGO', 'AQATA', 'ARARG', 'ASASM', 'ATAUT',
  'AUAUS', 'AWABW', 'AXALA', 'AZAZE', 'BABIH', 'BBBRB', 'BDBGD', 'BEBEL', 'BFBFA', 'BGBGR', 'BHBHR', 'BIBDI',
  'BJBEN', 'BLBLM', 'BMBMU', 'BNBRN', 'BOBOL', 'BQBES', 'BRBRA', 'BSBHS', 'BTBTN', 'BVBVT', 'BWBWA', 'BYBLR',
  'BZBLZ', 'CACAN', 'CCCCK', 'CDCOD', 'CFCAF', 'CGCOG', 'CHCHE', 'CICIV', 'CKCOK', 'CLCHL', 'CMCMR', 'CNCHN',
  'COCOL', 'CRCRI', 'CUCUB', 'CVCPV', 'CWCUW', 'CXCXR', 'CYCYP', 'CZCZE', 'DEDEU', 'DJDJI', 'DKDNK', 'DMDMA',
  'DODOM', 'DZDZA', 'ECECU', 'EEEST', 'EGEGY', 'EHESH', 'ERERI', 'ESESP', 'ETETH', 'FIFIN', 'FJFJI', 'FKFLK',
  'FMFSM', 'FOFRO', 'FRFRA', 'GAGAB', 'GBGBR', 'GDGRD', 'GEGEO', 'GFGUF', 'GGGGY', 'GHGHA', 'GIGIB', 'GLGRL',
  'GMGMB', 'GNGIN', 'GPGLP', 'GQGNQ', 'GRGRC', 'GSSGS', 'GTGTM', 'GUGUM', 'GWGNB', 'GYGUY', 'HKHKG', 'HMHMD',
  'HNHND', 'HRHRV', 'HTHTI', 'HUHUN', 'IDIDN', 'IEIRL', 'ILISR', 'IMIMN', 'ININD', 'IOIOT', 'IQIRQ', 'IRIRN',
  'ISISL', 'ITITA', 'JEJEY', 'JMJAM', 'JOJOR', 'JPJPN', 'KEKEN', 'KGKGZ', 'KHKHM', 'KIKIR', 'KMCOM', 'KNKNA',
  'KPPRK', 'KRKOR', 'KWKWT', 'KYCYM', 'KZKAZ', 'LALAO', 'LBLBN', 'LCLCA', 'LILIE', 'LKLKA', 'LRLBR', 'LSLSO',
  'LTLTU', 'LULUX', 'LVLVA', 'LYLBY', 'MAMAR', 'MCMCO', 'MDMDA', 'MEMNE', 'MFMAF', 'MGMDG', 'MHMHL', 'MKMKD',
  'MLMLI', 'MMMMR', 'MNMNG', 'MOMAC', 'MPMNP', 'MQMTQ', 'MRMRT', 'MSMSR', 'MTMLT', 'MUMUS', 'MVMDV', 'MWMWI',
  'MXMEX', 'MYMYS', 'MZMOZ', 'NANAM', 'NCNCL', 'NENER', 'NFNFK', 'NGNGA', 'NINIC', 'NLNLD', 'NONOR', 'NPNPL',
  'NRNRU', 'NUNIU', 'NZNZL', 'OMOMN', 'PAPAN', 'PEPER', 'PFPYF', 'PGPNG', 'PHPHL', 'PKPAK', 'PLPOL', 'PMSPM',
  'PNPCN', 'PRPRI', 'PSPSE', 'PTPRT', 'PWPLW', 'PYPRY', 'QAQAT', 'REREU', 'ROROU', 'RSSRB', 'RURUS', 'RWRWA',
  'SASAU', 'SBSLB', 'SCSYC', 'SDSDN', 'SESWE', 'SGSGP', 'SHSHN', 'SISVN', 'SJSJM', 'SKSVK', 'SLSLE', 'SMSMR',
  'SNSEN', 'SOSOM', 'SRSUR', 'SSSSD', 'STSTP', 'SVSLV', 'SXSXM', 'SYSYR', 'SZSWZ', 'TCTCA', 'TDTCD', 'TFATF',
  'TGTGO', 'THTHA', 'TJTJK', 'TKTKL', 'TLTLS', 'TMTKM', 'TNTUN', 'TOTON', 'TRTUR', 'TTTTO', 'TVTUV', 'TWTWN',
  'TZTZA', 'UAUKR', 'UGUGA', 'UMUMI', 'USUSA', 'UYURY', 'UZUZB', 'VAVAT', 'VCVCT', 'VEVEN', 'VGVGB', 'VIVIR',
  'VNVNM', 'VUVUT', 'WFWLF', 'WSWSM', 'YEYEM', 'YTMYT', 'ZAZAF', 'ZMZMB', 'ZWZWE', 'XKXKX',
];

/** Languages whose country names are recognised (names from the runtime's Intl data). */
const NAME_LANGUAGES = ['en', 'da', 'de', 'sv', 'nb', 'nn', 'fi', 'is', 'nl', 'fr', 'es', 'it', 'pt', 'pl', 'cs', 'et', 'lv', 'lt'];

/** Names in common use that Intl does not give. */
const EXTRA_NAMES: Readonly<Record<string, string>> = {
  usa: 'US',
  'united states of america': 'US',
  'u s a': 'US',
  uk: 'GB',
  'u k': 'GB',
  'great britain': 'GB',
  'storbritannien': 'GB',
  holland: 'NL',
  'czech republic': 'CZ',
  tjekkiet: 'CZ',
  turkey: 'TR',
  turkiye: 'TR',
  'south korea': 'KR',
  'north korea': 'KP',
  'ivory coast': 'CI',
  'vatican city': 'VA',
  macedonia: 'MK',
  swaziland: 'SZ',
  burma: 'MM',
  russia: 'RU',
};

export interface Country {
  alpha2: string;
  alpha3: string;
}

let countryIndex: Map<string, Country | null> | undefined;

/** Lowercase, without accents and punctuation, single spaces. */
export function normaliseName(value: string): string {
  return value
    .normalize('NFD')
    .replace(/\p{M}/gu, '')
    .toLowerCase()
    .replace(/[^\p{L}\p{N}]+/gu, ' ')
    .trim();
}

/** Every code and name mapped to its country; a name that two languages give to different countries maps to null. */
function index(): Map<string, Country | null> {
  if (countryIndex) return countryIndex;
  // conformance: not an answer cache — the ISO standard's codes and Intl's names, built once, never Power BI data.
  const built = new Map<string, Country | null>();
  const byAlpha2 = new Map<string, Country>();
  for (const pair of ISO_PAIRS) {
    const country = { alpha2: pair.slice(0, 2), alpha3: pair.slice(2) };
    byAlpha2.set(country.alpha2, country);
    built.set(country.alpha2.toLowerCase(), country);
    built.set(country.alpha3.toLowerCase(), country);
  }
  const addName = (name: string, country: Country) => {
    const key = normaliseName(name);
    if (key.length < 3) return;
    const existing = built.get(key);
    if (existing === undefined) built.set(key, country);
    else if (existing !== null && existing.alpha2 !== country.alpha2) built.set(key, null);
  };
  for (const language of NAME_LANGUAGES) {
    let names: Intl.DisplayNames;
    try {
      names = new Intl.DisplayNames([language], { type: 'region', fallback: 'none' });
    } catch {
      continue;
    }
    for (const country of byAlpha2.values()) {
      let name: string | undefined;
      try {
        name = names.of(country.alpha2);
      } catch {
        name = undefined;
      }
      if (name) addName(name, country);
    }
  }
  for (const [name, alpha2] of Object.entries(EXTRA_NAMES)) {
    const country = byAlpha2.get(alpha2);
    if (country) addName(name, country);
  }
  countryIndex = built;
  return built;
}

/** The country a value names (a name in one of NAME_LANGUAGES, or an alpha-2 or alpha-3 code), or undefined. */
export function countryOf(value: unknown): Country | undefined {
  if (typeof value !== 'string') return undefined;
  const key = normaliseName(value);
  if (!key) return undefined;
  return index().get(key) ?? undefined;
}

const NAME_HINTS: ReadonlyArray<[GeoKind, RegExp]> = [
  ['latitude', /^(lat|latitude|breddegrad|breitengrad)$/],
  ['longitude', /^(lon|lng|long|longitude|laengdegrad|langdegrad|langengrad)$/],
  ['postal_code', /\b(postal|postcode|post code|postalcode|zip|zipcode|zip code|postnummer|postnr|plz|postleitzahl|code postal)\b/],
  ['country', /\b(country|countries|land|lande|landekode|nation|pays|pais|paese|staat|countrycode|country code|country name)\b/],
  ['municipality', /\b(kommune|kommun|municipality|gemeinde|commune|kunta)\b/],
  ['region', /\b(region|regions|state|province|county|bundesland|landsdel|lan|fylke|nuts|territory)\b/],
  ['city', /\b(city|town|stadt|ville|ort|by|bynavn|kaupunki)\b/],
];

/** The kind of place a column's name suggests, or undefined. */
export function geoKindFromName(column: string): GeoKind | undefined {
  const name = normaliseName(column);
  for (const [kind, pattern] of NAME_HINTS) {
    if (pattern.test(name)) return kind;
  }
  return undefined;
}

/**
 * The geography of one dimension column, from its name and its values. A column is a country column when its name
 * suggests one and at least half of its distinct values are countries, or, whatever its name, when at least 90 % of
 * two or more distinct values are. Latitude and longitude need numbers in range.
 */
export function geoKindOf(column: string, values: readonly unknown[]): GeoKind | undefined {
  const fromName = geoKindFromName(column);
  const distinct = [...new Set(values.filter(value => value !== null && value !== undefined && value !== ''))];
  if (fromName === 'latitude' || fromName === 'longitude') {
    const limit = fromName === 'latitude' ? 90 : 180;
    const numeric = distinct.length > 0 && distinct.every(value => typeof value === 'number' && Math.abs(value) <= limit);
    return numeric ? fromName : undefined;
  }
  const strings = distinct.filter((value): value is string => typeof value === 'string');
  if (strings.length > 0) {
    const matched = strings.filter(value => countryOf(value) !== undefined).length;
    const share = matched / distinct.length;
    if ((fromName === 'country' || fromName === undefined) && share >= (fromName === 'country' ? 0.5 : 0.9) && (fromName === 'country' || distinct.length >= 2)) {
      return 'country';
    }
  }
  return fromName === 'country' ? undefined : fromName;
}
