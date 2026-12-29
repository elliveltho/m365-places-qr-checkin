import type { MSGraphClientV3 } from '@microsoft/sp-http';

export interface IGraphUserProfile {
  id: string;
  displayName: string;
  userPrincipalName: string;
  mail?: string;
}

export type PlaceMode = 'workLocation' | 'deskCheckIn' | 'dropInDesk';

export type SupportedPlaceType = 'building' | 'floor' | 'desk' | 'room';

export interface IResolvedPlaceContext {
  requestedPlaceId: string;
  requestedType: SupportedPlaceType;
  mode: PlaceMode;
  displayName: string;
  placeModeType?: string;
  deskMailbox?: string;
  buildingPlaceId?: string;
  buildingName?: string;
  floorName?: string;
  sectionName?: string;
  addressText?: string;
}

export interface IWorkLocationOccurrence {
  id?: string;
  workLocationType: string;
  placeId?: string;
  start?: { dateTime: string; timeZone: string };
  end?: { dateTime: string; timeZone: string };
}

export interface IWorkLocationEvaluation {
  localDate: string;
  startUtc: string;
  endUtc: string;
  occurrence?: IWorkLocationOccurrence;
  isCheckedInAtTarget: boolean;
}

export interface IGraphDateTimeTimeZone {
  dateTime?: string;
  timeZone?: string;
}

export interface IGraphEmailAddress {
  name?: string;
  address?: string;
}

export interface IGraphAttendee {
  type?: string;
  emailAddress?: IGraphEmailAddress;
  status?: {
    response?: string;
    time?: string;
  };
}

export interface IGraphLocation {
  displayName?: string;
  locationUri?: string;
  uniqueId?: string;
}

export interface IGraphCalendarEvent {
  id: string;
  iCalUId?: string;
  subject?: string;
  start?: IGraphDateTimeTimeZone;
  end?: IGraphDateTimeTimeZone;
  isAllDay?: boolean;
  isCancelled?: boolean;
  attendees?: IGraphAttendee[];
  location?: IGraphLocation;
  locations?: IGraphLocation[];
  organizer?: {
    emailAddress?: IGraphEmailAddress;
  };
}

export interface IDeskBookingSummary {
  eventId: string;
  iCalUId: string;
  subject: string;
  startUtc: string;
  endUtc: string;
  resourceResponse: string;
}

export interface IDeskReservationMatch {
  activeBooking?: IDeskBookingSummary;
  pendingAcceptanceBooking?: IDeskBookingSummary;
  upcomingBooking?: IDeskBookingSummary;
}

export type DeskEvaluationState =
  | 'scenarioA_ready'
  | 'scenarioB_noBookingFree'
  | 'scenarioC_occupiedByOther'
  | 'scenarioD_alreadyCheckedIn'
  | 'upcomingToday'
  | 'pendingResourceAccept'
  | 'dropInMode';

export interface ICheckInClaim {
  calendarEventId: string;
  createdDateTime?: string;
  checkInMethod?: string;
}

export interface IDeskCheckInEvaluation {
  state: DeskEvaluationState;
  localDate: string;
  activeBooking?: IDeskBookingSummary;
  pendingAcceptanceBooking?: IDeskBookingSummary;
  upcomingBooking?: IDeskBookingSummary;
  existingClaim?: ICheckInClaim;
  availabilityView?: string;
}

export interface IDeskSubmitResult {
  confirmed: boolean;
  claim?: ICheckInClaim;
  officeLocationUpdated: boolean;
  officeLocationError?: string;
  evaluation: IDeskCheckInEvaluation;
}

export interface IExtractedPlaceId {
  placeId: string;
  paramName: string;
  source: 'url' | 'property' | 'none';
}

export interface IUtcDateRange {
  localDate: string;
  startUtc: string;
  endUtc: string;
}

interface IGraphPlaceResponse {
  '@odata.type'?: string;
  id?: string;
  placeId?: string;
  displayName?: string;
  parentId?: string;
  address?: {
    street?: string;
    city?: string;
    state?: string;
    postalCode?: string;
  };
  mode?: {
    '@odata.type'?: string;
  };
  mailboxDetails?: {
    emailAddress?: string;
  };
}

interface IOccurrencesViewResponse {
  value?: IWorkLocationOccurrence[];
}

interface ICalendarViewResponse {
  value?: IGraphCalendarEvent[];
}

interface IScheduleItemResponse {
  availabilityView?: string;
}

interface IGetScheduleResponse {
  value?: IScheduleItemResponse[];
}

interface IGraphCheckInClaimResponse {
  calendarEventId?: string;
  createdDateTime?: string;
  checkInMethod?: string;
}

interface IGraphErrorInfo {
  statusCode?: number;
  code?: string;
  message: string;
}

const UUID_REGEX: RegExp = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
const NIL_UUID: string = '00000000-0000-0000-0000-000000000000';
const TIMEZONE_OFFSET_REGEX: RegExp = /(?:Z|[+-]\d{2}:?\d{2})$/i;
const LICENSING_ERROR_REGEX: RegExp =
  /(mtss|teams\s+shared\s+space|shared\s+spaces?\s+license|license|licen[cç]a|entitlement|\bsku\b|plan\s+required|missing\s+license)/i;

const QUERY_PARAM_PRIORITY: ReadonlyArray<{ key: string; canonical: string }> = [
  { key: 'placeid', canonical: 'placeId' },
  { key: 'predio', canonical: 'predio' },
  { key: 'mesa', canonical: 'mesa' },
  { key: 'local', canonical: 'local' }
];

const RETRY_DELAY_MS: number = 1500;
const SCHEDULE_WINDOW_MS: number = 30 * 60 * 1000;
const MAX_PARENT_TRAVERSAL_DEPTH: number = 4;

const CALENDAR_VIEW_SELECT: string =
  'id,iCalUId,subject,start,end,isAllDay,isCancelled,attendees,location,locations,organizer';

const NOT_FOUND_CODES: ReadonlyArray<string> = [
  'notfound',
  'itemnotfound',
  'resourcenotfound',
  'erroritemnotfound'
];

function padTwoDigits(n: number): string {
  return n < 10 ? `0${n}` : `${n}`;
}

function toIsoSeconds(d: Date): string {
  return d.toISOString().replace(/\.\d{3}Z$/, 'Z');
}

function toGraphDateTimeUtc(d: Date): string {
  return toIsoSeconds(d).replace(/Z$/, '');
}

function normalizeEmail(value: string | undefined): string {
  if (!value) {
    return '';
  }
  return value.trim().toLowerCase().replace(/^mailto:/i, '');
}

function formatAddress(addr: IGraphPlaceResponse['address']): string | undefined {
  if (!addr) {
    return undefined;
  }
  const parts: string[] = [];
  if (addr.street) {
    parts.push(addr.street.trim());
  }
  if (addr.city && addr.state) {
    parts.push(`${addr.city.trim()} - ${addr.state.trim()}`);
  } else if (addr.city) {
    parts.push(addr.city.trim());
  }
  if (addr.postalCode) {
    parts.push(`CEP ${addr.postalCode.trim()}`);
  }
  return parts.length > 0 ? parts.join(', ') : undefined;
}

function isRecord(value: unknown): value is Record<string, unknown> {
  return typeof value === 'object' && value !== null;
}

function extractErrorInfo(err: unknown): IGraphErrorInfo {
  if (typeof err === 'string') {
    return { message: err };
  }
  if (!isRecord(err)) {
    return { message: '' };
  }

  let statusCode: number | undefined;
  if (typeof err.statusCode === 'number') {
    statusCode = err.statusCode;
  } else if (typeof err.status === 'number') {
    statusCode = err.status;
  }

  let code: string | undefined;
  if (typeof err.code === 'string') {
    code = err.code;
  }

  const messageParts: string[] = [];
  if (typeof err.message === 'string' && err.message.trim().length > 0) {
    messageParts.push(err.message.trim());
  }
  if (typeof err.body === 'string' && err.body.trim().length > 0) {
    messageParts.push(err.body.trim());
  } else if (isRecord(err.body)) {
    if (typeof err.body.message === 'string' && err.body.message.trim().length > 0) {
      messageParts.push(err.body.message.trim());
    }
    if (typeof err.body.code === 'string' && !code) {
      code = err.body.code;
    }
    if (isRecord(err.body.error)) {
      if (typeof err.body.error.code === 'string' && !code) {
        code = err.body.error.code;
      }
      if (typeof err.body.error.message === 'string' && err.body.error.message.trim().length > 0) {
        messageParts.push(err.body.error.message.trim());
      }
    }
  }
  if (isRecord(err.error)) {
    if (typeof err.error.code === 'string' && !code) {
      code = err.error.code;
    }
    if (typeof err.error.message === 'string' && err.error.message.trim().length > 0) {
      messageParts.push(err.error.message.trim());
    }
  }

  return {
    statusCode,
    code,
    message: messageParts.join(' | ')
  };
}

function isNotFoundError(err: unknown): boolean {
  const info = extractErrorInfo(err);
  if (info.statusCode === 404) {
    return true;
  }
  if (info.code) {
    const normalizedCode = info.code.trim().toLowerCase();
    return NOT_FOUND_CODES.indexOf(normalizedCode) >= 0;
  }
  return false;
}

function sleep(ms: number): Promise<void> {
  return new Promise<void>((resolve) => {
    setTimeout(resolve, ms);
  });
}

function isOccurrenceAtTarget(
  occurrence: IWorkLocationOccurrence | undefined,
  targetBuildingPlaceId: string
): boolean {
  if (!occurrence) {
    return false;
  }
  const type = (occurrence.workLocationType || '').trim().toLowerCase();
  const placeId = (occurrence.placeId || '').trim().toLowerCase();
  return type === 'office' && placeId === targetBuildingPlaceId.trim().toLowerCase();
}

function findMatchingLocation(
  event: IGraphCalendarEvent,
  targetMailbox: string
): { matchedLocationUri: boolean; matchedUniqueId: boolean } {
  const candidates: IGraphLocation[] = [];
  if (event.location) {
    candidates.push(event.location);
  }
  if (Array.isArray(event.locations)) {
    for (let i = 0; i < event.locations.length; i++) {
      candidates.push(event.locations[i]);
    }
  }

  let matchedLocationUri = false;
  let matchedUniqueId = false;

  for (let i = 0; i < candidates.length; i++) {
    const loc = candidates[i];
    if (!loc) {
      continue;
    }
    if (normalizeEmail(loc.locationUri) === targetMailbox) {
      matchedLocationUri = true;
    }
    if (normalizeEmail(loc.uniqueId) === targetMailbox) {
      matchedUniqueId = true;
    }
  }

  return { matchedLocationUri, matchedUniqueId };
}

/**
 * Valida se o valor é um UUID bem formado e rejeita o UUID nulo.
 */
export function isValidPlaceId(value: string): boolean {
  if (typeof value !== 'string') {
    return false;
  }
  const trimmed = value.trim().toLowerCase();
  if (!trimmed || trimmed === NIL_UUID) {
    return false;
  }
  return UUID_REGEX.test(trimmed);
}

/**
 * Extrai o placeId da query string respeitando a ordem de prioridade:
 * placeId -> predio -> mesa -> local (case-insensitive), com fallback em defaultPlaceId.
 */
export function extractPlaceIdFromSearch(
  search: string,
  defaultPlaceId?: string
): IExtractedPlaceId {
  const params = new URLSearchParams(search || '');
  const lowered: Record<string, string> = {};

  params.forEach((value, key) => {
    const normalizedKey = key.trim().toLowerCase();
    const trimmedValue = value.trim();
    if (trimmedValue && lowered[normalizedKey] === undefined) {
      lowered[normalizedKey] = trimmedValue;
    }
  });

  for (let i = 0; i < QUERY_PARAM_PRIORITY.length; i++) {
    const entry = QUERY_PARAM_PRIORITY[i];
    const found = lowered[entry.key];
    if (found) {
      return {
        placeId: found,
        paramName: entry.canonical,
        source: 'url'
      };
    }
  }

  const fallback = typeof defaultPlaceId === 'string' ? defaultPlaceId.trim() : '';
  if (fallback) {
    return {
      placeId: fallback,
      paramName: 'defaultPlaceId',
      source: 'property'
    };
  }

  return {
    placeId: '',
    paramName: '',
    source: 'none'
  };
}

/**
 * Calcula a janela de hoje (00:00:00 -> 23:59:59) no fuso local e converte para ISO UTC sem milissegundos.
 */
export function getTodayUtcRange(now: Date = new Date()): IUtcDateRange {
  const year = now.getFullYear();
  const month = now.getMonth();
  const day = now.getDate();

  const localStart = new Date(year, month, day, 0, 0, 0, 0);
  const localEnd = new Date(year, month, day, 23, 59, 59, 0);
  const localDate = `${year}-${padTwoDigits(month + 1)}-${padTwoDigits(day)}`;

  return {
    localDate,
    startUtc: toIsoSeconds(localStart),
    endUtc: toIsoSeconds(localEnd)
  };
}

/**
 * Faz parse seguro de data/hora retornada pelo Microsoft Graph.
 * Quando timeZone é UTC e o string não inclui offset explícito, adiciona 'Z'.
 */
export function parseGraphUtcDate(dt: IGraphDateTimeTimeZone | undefined): Date | undefined {
  if (!dt || typeof dt.dateTime !== 'string') {
    return undefined;
  }
  const raw = dt.dateTime.trim();
  if (!raw) {
    return undefined;
  }

  const tz = typeof dt.timeZone === 'string' ? dt.timeZone.trim().toLowerCase() : '';
  const hasOffset = TIMEZONE_OFFSET_REGEX.test(raw);
  const isUtcZone = !tz || tz === 'utc' || tz === 'etc/utc' || tz === 'coordinated universal time';
  const normalized = !hasOffset && isUtcZone ? `${raw}Z` : raw;

  const parsed = new Date(normalized);
  if (isNaN(parsed.getTime())) {
    return undefined;
  }
  return parsed;
}

/**
 * Correlaciona os eventos do calendário do usuário com a caixa de correio da mesa/sala.
 * Preserva eventId e iCalUId estritamente separados.
 */
export function matchDeskReservation(
  events: IGraphCalendarEvent[],
  deskMailbox: string,
  now: Date = new Date()
): IDeskReservationMatch {
  const targetMailbox = normalizeEmail(deskMailbox);
  if (!targetMailbox || !Array.isArray(events)) {
    return {};
  }

  const nowMs = now.getTime();
  let activeBooking: IDeskBookingSummary | undefined;
  let pendingAcceptanceBooking: IDeskBookingSummary | undefined;
  let upcomingBooking: IDeskBookingSummary | undefined;
  let upcomingStartMs: number = Number.POSITIVE_INFINITY;

  for (let i = 0; i < events.length; i++) {
    const event = events[i];
    if (!event || event.isCancelled === true) {
      continue;
    }

    const eventId = typeof event.id === 'string' ? event.id.trim() : '';
    const iCalUId = typeof event.iCalUId === 'string' ? event.iCalUId.trim() : '';
    if (!eventId || !iCalUId || iCalUId === eventId) {
      continue;
    }

    const startDate = parseGraphUtcDate(event.start);
    const endDate = parseGraphUtcDate(event.end);
    if (!startDate || !endDate || endDate.getTime() < startDate.getTime()) {
      continue;
    }

    let matchedAttendee: IGraphAttendee | undefined;
    if (Array.isArray(event.attendees)) {
      for (let j = 0; j < event.attendees.length; j++) {
        const attendee = event.attendees[j];
        if (attendee && normalizeEmail(attendee.emailAddress?.address) === targetMailbox) {
          matchedAttendee = attendee;
          break;
        }
      }
    }

    const attendeeResponse = matchedAttendee
      ? (matchedAttendee.status?.response || 'none').trim().toLowerCase()
      : '';

    if (matchedAttendee && attendeeResponse === 'declined') {
      continue;
    }

    const locationMatch = findMatchingLocation(event, targetMailbox);
    const hasMatch = Boolean(
      matchedAttendee || locationMatch.matchedLocationUri || locationMatch.matchedUniqueId
    );
    if (!hasMatch) {
      continue;
    }

    const summary: IDeskBookingSummary = {
      eventId,
      iCalUId,
      subject: (event.subject || '').trim() || 'Reserva de mesa',
      startUtc: toIsoSeconds(startDate),
      endUtc: toIsoSeconds(endDate),
      resourceResponse: matchedAttendee ? attendeeResponse || 'none' : 'unknown'
    };

    const startMs = startDate.getTime();
    const endMs = endDate.getTime();

    if (startMs <= nowMs && nowMs <= endMs) {
      const isAccepted =
        attendeeResponse === 'accepted' || (!matchedAttendee && locationMatch.matchedLocationUri);

      if (isAccepted) {
        if (!activeBooking) {
          activeBooking = summary;
        }
      } else if (!pendingAcceptanceBooking) {
        pendingAcceptanceBooking = summary;
      }
    } else if (nowMs < startMs && startMs < upcomingStartMs) {
      upcomingStartMs = startMs;
      upcomingBooking = summary;
    }
  }

  const result: IDeskReservationMatch = {};
  if (activeBooking) {
    result.activeBooking = activeBooking;
  }
  if (pendingAcceptanceBooking) {
    result.pendingAcceptanceBooking = pendingAcceptanceBooking;
  }
  if (upcomingBooking) {
    result.upcomingBooking = upcomingBooking;
  }
  return result;
}

/**
 * Detecta erros relacionados a licenciamento/entitlement (ex.: Teams Shared Space / SKU ausente).
 */
export function isLicensingError(err: unknown): boolean {
  const info = extractErrorInfo(err);
  const combined = `${info.code || ''} ${info.message}`;
  return LICENSING_ERROR_REGEX.test(combined);
}

/**
 * Serviço híbrido Microsoft Graph v1.0 com allowlist fechada de 8 endpoints:
 * 1. GET  /me
 * 2. GET  /places/{placeId}
 * 3. GET  /me/settings/workHoursAndLocations/occurrencesView(startDateTime='...',endDateTime='...')
 * 4. POST /me/settings/workHoursAndLocations/occurrences/setCurrentLocation
 * 5. GET  /me/calendarView (Prefer: outlook.timezone="UTC")
 * 6. POST /me/calendar/getSchedule (apenas availabilityView, nunca scheduleItems)
 * 7. GET  /places/{deskPlaceId}/checkIns/{iCalUId}
 * 8. POST /places/{deskPlaceId}/checkIns
 */
export class PlacesHybridGraphService {
  private readonly _client: MSGraphClientV3;

  public constructor(client: MSGraphClientV3) {
    this._client = client;
  }

  public async getMe(): Promise<IGraphUserProfile> {
    const resp = (await this._client
      .api('/me')
      .version('v1.0')
      .select('id,displayName,userPrincipalName,mail')
      .get()) as IGraphUserProfile;

    return {
      id: resp.id,
      displayName: resp.displayName,
      userPrincipalName: resp.userPrincipalName,
      mail: resp.mail
    };
  }

  public async resolvePlaceContext(rawPlaceId: string): Promise<IResolvedPlaceContext> {
    const placeId = (rawPlaceId || '').trim().toLowerCase();
    if (!isValidPlaceId(placeId)) {
      throw new Error('Identificador do local inválido (formato UUID esperado).');
    }

    const place = (await this._client
      .api(`/places/${placeId}`)
      .version('v1.0')
      .get()) as IGraphPlaceResponse;

    const odataType = (place['@odata.type'] || '').trim().toLowerCase();
    const resolvedId = (place.placeId || place.id || placeId).trim().toLowerCase();
    const displayName = (place.displayName || '').trim() || 'Local sem nome cadastrado';
    const placeModeType = place.mode?.['@odata.type']?.trim();
    const deskMailbox = (place.mailboxDetails?.emailAddress || '').trim() || undefined;

    if (odataType === '#microsoft.graph.building') {
      if (!isValidPlaceId(resolvedId)) {
        throw new Error('O Microsoft Graph retornou um prédio sem identificador válido.');
      }
      return {
        requestedPlaceId: placeId,
        requestedType: 'building',
        mode: 'workLocation',
        displayName,
        placeModeType,
        buildingPlaceId: resolvedId,
        buildingName: displayName,
        addressText: formatAddress(place.address)
      };
    }

    let requestedType: SupportedPlaceType;
    let mode: PlaceMode;

    if (odataType === '#microsoft.graph.floor') {
      requestedType = 'floor';
      mode = 'workLocation';
    } else if (odataType === '#microsoft.graph.desk' || odataType === '#microsoft.graph.room') {
      requestedType = odataType === '#microsoft.graph.desk' ? 'desk' : 'room';
      const normalizedMode = (placeModeType || '').toLowerCase();

      if (normalizedMode === '#microsoft.graph.dropinplacemode') {
        mode = 'dropInDesk';
      } else if (
        deskMailbox &&
        (!normalizedMode || normalizedMode === '#microsoft.graph.reservableplacemode')
      ) {
        mode = 'deskCheckIn';
      } else {
        throw new Error(
          'Esta mesa ou sala não está configurada como reservável com caixa de correio nem como uso livre (drop-in) no Microsoft Places.'
        );
      }
    } else if (odataType === '#microsoft.graph.section') {
      throw new Error(
        'O código informado corresponde a uma seção/setor, que não suporta check-in direto. Utilize o QR Code de um prédio, andar, mesa ou sala.'
      );
    } else {
      throw new Error(
        'O código informado não corresponde a um prédio, andar, mesa ou sala válido no Microsoft Places.'
      );
    }

    const context: IResolvedPlaceContext = {
      requestedPlaceId: placeId,
      requestedType,
      mode,
      displayName,
      placeModeType,
      deskMailbox: requestedType === 'desk' || requestedType === 'room' ? deskMailbox : undefined,
      floorName: requestedType === 'floor' ? displayName : undefined,
      addressText: formatAddress(place.address)
    };

    await this._populateAncestors(context, place.parentId, placeId);
    return context;
  }

  public async getTodayWorkLocation(now: Date = new Date()): Promise<{
    localDate: string;
    startUtc: string;
    endUtc: string;
    occurrence?: IWorkLocationOccurrence;
  }> {
    const { localDate, startUtc, endUtc, items } = await this._fetchTodayWorkLocations(now);
    const current = this._pickCurrentOccurrence(items);

    return {
      localDate,
      startUtc,
      endUtc,
      occurrence: current
    };
  }

  public async evaluateWorkLocationState(
    buildingPlaceId: string,
    now: Date = new Date()
  ): Promise<IWorkLocationEvaluation> {
    const cleanId = (buildingPlaceId || '').trim().toLowerCase();
    if (!isValidPlaceId(cleanId)) {
      throw new Error('Identificador de prédio inválido para consultar localização de trabalho.');
    }

    const { localDate, startUtc, endUtc, items } = await this._fetchTodayWorkLocations(now);
    const current = this._pickCurrentOccurrence(items, cleanId);

    return {
      localDate,
      startUtc,
      endUtc,
      occurrence: current,
      isCheckedInAtTarget: isOccurrenceAtTarget(current, cleanId)
    };
  }

  public async submitWorkLocationCheckIn(
    buildingPlaceId: string,
    now: Date = new Date()
  ): Promise<IWorkLocationEvaluation> {
    const cleanId = (buildingPlaceId || '').trim().toLowerCase();
    if (!isValidPlaceId(cleanId)) {
      throw new Error('PlaceId do prédio inválido para registro de localização.');
    }

    await this._client
      .api('/me/settings/workHoursAndLocations/occurrences/setCurrentLocation')
      .version('v1.0')
      .post({
        workLocationType: 'office',
        placeId: cleanId,
        updateScope: 'currentDay'
      });

    const firstEvaluation = await this.evaluateWorkLocationState(cleanId, now);
    if (firstEvaluation.isCheckedInAtTarget) {
      return firstEvaluation;
    }

    await sleep(RETRY_DELAY_MS);
    return this.evaluateWorkLocationState(cleanId, now);
  }

  public async evaluateDeskState(
    place: IResolvedPlaceContext,
    now: Date = new Date()
  ): Promise<IDeskCheckInEvaluation> {
    const { localDate, startUtc, endUtc } = getTodayUtcRange(now);

    if (place.mode === 'dropInDesk') {
      return {
        state: 'dropInMode',
        localDate
      };
    }

    const deskPlaceId = (place.requestedPlaceId || '').trim().toLowerCase();
    if (!isValidPlaceId(deskPlaceId)) {
      throw new Error('Identificador da mesa ou sala inválido.');
    }
    const deskMailbox = (place.deskMailbox || '').trim();
    if (!deskMailbox) {
      throw new Error('A mesa ou sala informada não possui caixa de correio configurada no Microsoft Places.');
    }

    const calendarResponse = (await this._client
      .api('/me/calendarView')
      .version('v1.0')
      .header('Prefer', 'outlook.timezone="UTC"')
      .query({
        startDateTime: startUtc,
        endDateTime: endUtc
      })
      .select(CALENDAR_VIEW_SELECT)
      .top(50)
      .get()) as ICalendarViewResponse;

    const events = Array.isArray(calendarResponse?.value) ? calendarResponse.value : [];
    const match = matchDeskReservation(events, deskMailbox, now);

    if (match.activeBooking) {
      const existingClaim = await this._getExistingCheckInClaim(
        deskPlaceId,
        match.activeBooking.iCalUId
      );

      if (existingClaim) {
        return {
          state: 'scenarioD_alreadyCheckedIn',
          localDate,
          activeBooking: match.activeBooking,
          pendingAcceptanceBooking: match.pendingAcceptanceBooking,
          upcomingBooking: match.upcomingBooking,
          existingClaim
        };
      }

      return {
        state: 'scenarioA_ready',
        localDate,
        activeBooking: match.activeBooking,
        pendingAcceptanceBooking: match.pendingAcceptanceBooking,
        upcomingBooking: match.upcomingBooking
      };
    }

    if (match.pendingAcceptanceBooking) {
      return {
        state: 'pendingResourceAccept',
        localDate,
        pendingAcceptanceBooking: match.pendingAcceptanceBooking,
        upcomingBooking: match.upcomingBooking
      };
    }

    if (match.upcomingBooking) {
      return {
        state: 'upcomingToday',
        localDate,
        upcomingBooking: match.upcomingBooking
      };
    }

    const availabilityView = await this._getDeskAvailabilityView(deskMailbox, now);
    const isFree = availabilityView === '' || availabilityView.charAt(0) === '0';

    return {
      state: isFree ? 'scenarioB_noBookingFree' : 'scenarioC_occupiedByOther',
      localDate,
      availabilityView
    };
  }

  public async submitDeskCheckIn(
    place: IResolvedPlaceContext,
    iCalUId: string,
    alsoSetOfficeLocation: boolean,
    now: Date = new Date()
  ): Promise<IDeskSubmitResult> {
    const deskPlaceId = (place.requestedPlaceId || '').trim().toLowerCase();
    const targetICalUId = (iCalUId || '').trim();

    if (!isValidPlaceId(deskPlaceId)) {
      throw new Error('Identificador da mesa ou sala inválido para check-in.');
    }
    if (!targetICalUId) {
      throw new Error('Identificador da reserva (iCalUId) inválido para check-in.');
    }

    const preEvaluation = await this.evaluateDeskState(place, now);
    if (preEvaluation.state === 'scenarioD_alreadyCheckedIn') {
      return {
        confirmed: true,
        claim: preEvaluation.existingClaim,
        officeLocationUpdated: false,
        evaluation: preEvaluation
      };
    }

    if (
      preEvaluation.state !== 'scenarioA_ready' ||
      !preEvaluation.activeBooking ||
      preEvaluation.activeBooking.iCalUId !== targetICalUId
    ) {
      throw new Error(
        'Não há uma reserva ativa elegível para check-in nesta mesa no momento. Atualize a tela e tente novamente.'
      );
    }

    await this._client
      .api(`/places/${deskPlaceId}/checkIns`)
      .version('v1.0')
      .post({
        '@odata.type': '#microsoft.graph.checkInClaim',
        calendarEventId: targetICalUId,
        checkInMethod: 'manual'
      });

    let claim = await this._getExistingCheckInClaim(deskPlaceId, targetICalUId);
    if (!claim) {
      await sleep(RETRY_DELAY_MS);
      claim = await this._getExistingCheckInClaim(deskPlaceId, targetICalUId);
    }

    const confirmed = Boolean(claim);
    const evaluation: IDeskCheckInEvaluation = confirmed
      ? {
          state: 'scenarioD_alreadyCheckedIn',
          localDate: preEvaluation.localDate,
          activeBooking: preEvaluation.activeBooking,
          pendingAcceptanceBooking: preEvaluation.pendingAcceptanceBooking,
          upcomingBooking: preEvaluation.upcomingBooking,
          existingClaim: claim
        }
      : preEvaluation;

    let officeLocationUpdated = false;
    let officeLocationError: string | undefined;

    if (alsoSetOfficeLocation && place.buildingPlaceId) {
      try {
        const wlResult = await this.submitWorkLocationCheckIn(place.buildingPlaceId, now);
        officeLocationUpdated = wlResult.isCheckedInAtTarget;
      } catch (err) {
        const info = extractErrorInfo(err);
        officeLocationError =
          info.message || 'Não foi possível atualizar a localização de trabalho do dia.';
      }
    }

    return {
      confirmed,
      claim,
      officeLocationUpdated,
      officeLocationError,
      evaluation
    };
  }

  private async _populateAncestors(
    context: IResolvedPlaceContext,
    initialParentId: string | undefined,
    startPlaceId: string
  ): Promise<void> {
    const visited: Record<string, boolean> = {};
    visited[startPlaceId] = true;

    let currentParentId = (initialParentId || '').trim().toLowerCase();

    for (let depth = 0; depth < MAX_PARENT_TRAVERSAL_DEPTH; depth++) {
      if (!isValidPlaceId(currentParentId) || visited[currentParentId]) {
        return;
      }
      visited[currentParentId] = true;

      let ancestor: IGraphPlaceResponse;
      try {
        ancestor = (await this._client
          .api(`/places/${currentParentId}`)
          .version('v1.0')
          .get()) as IGraphPlaceResponse;
      } catch {
        return;
      }

      const ancestorType = (ancestor['@odata.type'] || '').trim().toLowerCase();
      const ancestorName = (ancestor.displayName || '').trim() || undefined;
      const ancestorAddress = formatAddress(ancestor.address);

      if (ancestorType === '#microsoft.graph.section') {
        if (!context.sectionName && ancestorName) {
          context.sectionName = ancestorName;
        }
      } else if (ancestorType === '#microsoft.graph.floor') {
        if (!context.floorName && ancestorName) {
          context.floorName = ancestorName;
        }
      } else if (ancestorType === '#microsoft.graph.building') {
        const buildingId = (ancestor.placeId || ancestor.id || currentParentId).trim().toLowerCase();
        if (isValidPlaceId(buildingId)) {
          context.buildingPlaceId = buildingId;
        }
        if (ancestorName) {
          context.buildingName = ancestorName;
        }
        if (ancestorAddress) {
          context.addressText = ancestorAddress;
        }
        return;
      }

      if (!context.addressText && ancestorAddress) {
        context.addressText = ancestorAddress;
      }

      currentParentId = (ancestor.parentId || '').trim().toLowerCase();
    }
  }

  private async _fetchTodayWorkLocations(now: Date): Promise<{
    localDate: string;
    startUtc: string;
    endUtc: string;
    items: IWorkLocationOccurrence[];
  }> {
    const { localDate, startUtc, endUtc } = getTodayUtcRange(now);
    const path = `/me/settings/workHoursAndLocations/occurrencesView(startDateTime='${startUtc}',endDateTime='${endUtc}')`;
    const resp = (await this._client
      .api(path)
      .version('v1.0')
      .get()) as IOccurrencesViewResponse;

    const items = Array.isArray(resp?.value) ? resp.value : [];
    return { localDate, startUtc, endUtc, items };
  }

  private _pickCurrentOccurrence(
    items: IWorkLocationOccurrence[],
    targetBuildingPlaceId?: string
  ): IWorkLocationOccurrence | undefined {
    if (targetBuildingPlaceId) {
      const targetMatch = items.find((item) => isOccurrenceAtTarget(item, targetBuildingPlaceId));
      if (targetMatch) {
        return targetMatch;
      }
    }
    const officeMatch = items.find(
      (item) => (item.workLocationType || '').trim().toLowerCase() === 'office'
    );
    return officeMatch || items[0];
  }

  private async _getExistingCheckInClaim(
    deskPlaceId: string,
    iCalUId: string
  ): Promise<ICheckInClaim | undefined> {
    const encodedId = encodeURIComponent(iCalUId);
    try {
      const resp = (await this._client
        .api(`/places/${deskPlaceId}/checkIns/${encodedId}`)
        .version('v1.0')
        .get()) as IGraphCheckInClaimResponse;

      return {
        calendarEventId: (resp?.calendarEventId || iCalUId).trim(),
        createdDateTime: resp?.createdDateTime,
        checkInMethod: resp?.checkInMethod
      };
    } catch (err) {
      if (isNotFoundError(err)) {
        return undefined;
      }
      throw err;
    }
  }

  private async _getDeskAvailabilityView(deskMailbox: string, now: Date): Promise<string> {
    const endTime = new Date(now.getTime() + SCHEDULE_WINDOW_MS);
    const resp = (await this._client
      .api('/me/calendar/getSchedule')
      .version('v1.0')
      .post({
        schedules: [deskMailbox],
        startTime: {
          dateTime: toGraphDateTimeUtc(now),
          timeZone: 'UTC'
        },
        endTime: {
          dateTime: toGraphDateTimeUtc(endTime),
          timeZone: 'UTC'
        },
        availabilityViewInterval: 30
      })) as IGetScheduleResponse;

    const first = Array.isArray(resp?.value) && resp.value.length > 0 ? resp.value[0] : undefined;
    return typeof first?.availabilityView === 'string' ? first.availabilityView.trim() : '';
  }
}
