import type { MSGraphClientV3 } from '@microsoft/sp-http';
import {
  PlacesHybridGraphService,
  extractPlaceIdFromSearch,
  getTodayUtcRange,
  isLicensingError,
  isValidPlaceId,
  matchDeskReservation,
  parseGraphUtcDate,
  type IGraphCalendarEvent,
  type IResolvedPlaceContext
} from './PlacesHybridGraphService';

const BUILDING_ID = '11111111-1111-4111-8111-111111111111';
const OTHER_BUILDING_ID = '22222222-2222-4222-8222-222222222222';
const FLOOR_ID = '33333333-3333-4333-8333-333333333333';
const SECTION_ID = '44444444-4444-4444-8444-444444444444';
const DESK_ID = '55555555-5555-4555-8555-555555555555';
const DROPIN_DESK_ID = '66666666-6666-4666-8666-666666666666';
const DESK_MAILBOX = 'desk-101@contoso.com';
const OTHER_MAILBOX = 'desk-202@contoso.com';
const FIXED_NOW = new Date('2026-06-15T14:00:00Z');

interface IMockCall {
  method: 'GET' | 'POST';
  path: string;
  body?: unknown;
  headers: Record<string, string>;
  query: Record<string, string>;
  select?: string;
  top?: number;
  version?: string;
}

interface IMockRouteHandlerResult {
  get?: (call: IMockCall) => Promise<unknown> | unknown;
  post?: (call: IMockCall) => Promise<unknown> | unknown;
}

function createMockGraphClient(handlers: IMockRouteHandlerResult): {
  client: MSGraphClientV3;
  calls: IMockCall[];
} {
  const calls: IMockCall[] = [];

  const client = {
    api: (path: string) => {
      const state: {
        version?: string;
        headers: Record<string, string>;
        query: Record<string, string>;
        select?: string;
        top?: number;
      } = {
        headers: {},
        query: {}
      };

      const chain = {
        version: (v: string) => {
          state.version = v;
          return chain;
        },
        header: (key: string, value: string) => {
          state.headers[key] = value;
          return chain;
        },
        query: (q: Record<string, string | number>) => {
          Object.keys(q).forEach((k) => {
            state.query[k] = String(q[k]);
          });
          return chain;
        },
        select: (s: string) => {
          state.select = s;
          return chain;
        },
        top: (t: number) => {
          state.top = t;
          return chain;
        },
        get: async (): Promise<unknown> => {
          const call: IMockCall = {
            method: 'GET',
            path,
            headers: { ...state.headers },
            query: { ...state.query },
            select: state.select,
            top: state.top,
            version: state.version
          };
          calls.push(call);
          if (!handlers.get) {
            throw new Error(`Unexpected GET call: ${path}`);
          }
          return handlers.get(call);
        },
        post: async (body: unknown): Promise<unknown> => {
          const call: IMockCall = {
            method: 'POST',
            path,
            body,
            headers: { ...state.headers },
            query: { ...state.query },
            select: state.select,
            top: state.top,
            version: state.version
          };
          calls.push(call);
          if (!handlers.post) {
            throw new Error(`Unexpected POST call: ${path}`);
          }
          return handlers.post(call);
        }
      };

      return chain;
    }
  } as unknown as MSGraphClientV3;

  return { client, calls };
}

function makeDeskContext(overrides?: Partial<IResolvedPlaceContext>): IResolvedPlaceContext {
  return {
    requestedPlaceId: DESK_ID,
    requestedType: 'desk',
    mode: 'deskCheckIn',
    displayName: 'Mesa 101',
    placeModeType: '#microsoft.graph.reservablePlaceMode',
    deskMailbox: DESK_MAILBOX,
    buildingPlaceId: BUILDING_ID,
    buildingName: 'Contoso HQ',
    floorName: 'Andar 3',
    sectionName: 'Ala Norte',
    ...overrides
  };
}

function makeEvent(overrides: Partial<IGraphCalendarEvent> & { id: string }): IGraphCalendarEvent {
  return {
    iCalUId: `ical-${overrides.id}`,
    subject: 'Reserva de estação',
    start: { dateTime: '2026-06-15T13:00:00', timeZone: 'UTC' },
    end: { dateTime: '2026-06-15T17:00:00', timeZone: 'UTC' },
    isCancelled: false,
    attendees: [
      {
        type: 'resource',
        emailAddress: { address: DESK_MAILBOX, name: 'Mesa 101' },
        status: { response: 'accepted' }
      }
    ],
    ...overrides
  };
}

describe('PlacesHybridGraphService helpers', () => {
  describe('isValidPlaceId', () => {
    it('aceita UUID válido em lowercase e uppercase', () => {
      expect(isValidPlaceId(BUILDING_ID)).toBe(true);
      expect(isValidPlaceId(BUILDING_ID.toUpperCase())).toBe(true);
      expect(isValidPlaceId(`  ${BUILDING_ID}  `)).toBe(true);
    });

    it('rejeita UUID nulo, vazio, malformado e XSS', () => {
      expect(isValidPlaceId('00000000-0000-0000-0000-000000000000')).toBe(false);
      expect(isValidPlaceId('')).toBe(false);
      expect(isValidPlaceId('   ')).toBe(false);
      expect(isValidPlaceId('not-a-uuid')).toBe(false);
      expect(isValidPlaceId('11111111-1111-4111-8111-11111111111')).toBe(false);
      expect(isValidPlaceId('<script>alert(1)</script>')).toBe(false);
    });
  });

  describe('extractPlaceIdFromSearch', () => {
    it('respeita prioridade placeId > predio > mesa > local', () => {
      expect(
        extractPlaceIdFromSearch(
          `?local=${SECTION_ID}&mesa=${DESK_ID}&predio=${BUILDING_ID}&placeId=${FLOOR_ID}`
        )
      ).toEqual({ placeId: FLOOR_ID, paramName: 'placeId', source: 'url' });

      expect(
        extractPlaceIdFromSearch(`?local=${SECTION_ID}&mesa=${DESK_ID}&predio=${BUILDING_ID}`)
      ).toEqual({ placeId: BUILDING_ID, paramName: 'predio', source: 'url' });

      expect(extractPlaceIdFromSearch(`?local=${SECTION_ID}&mesa=${DESK_ID}`)).toEqual({
        placeId: DESK_ID,
        paramName: 'mesa',
        source: 'url'
      });

      expect(extractPlaceIdFromSearch(`?local=${SECTION_ID}`)).toEqual({
        placeId: SECTION_ID,
        paramName: 'local',
        source: 'url'
      });
    });

    it('trata chaves da query string de forma case-insensitive', () => {
      expect(extractPlaceIdFromSearch(`?PLACEID=${DESK_ID}`)).toEqual({
        placeId: DESK_ID,
        paramName: 'placeId',
        source: 'url'
      });
      expect(extractPlaceIdFromSearch(`?Predio=${BUILDING_ID}`)).toEqual({
        placeId: BUILDING_ID,
        paramName: 'predio',
        source: 'url'
      });
    });

    it('faz fallback para defaultPlaceId quando a URL não tem parâmetro e retorna none quando vazio', () => {
      expect(extractPlaceIdFromSearch('?foo=bar', BUILDING_ID)).toEqual({
        placeId: BUILDING_ID,
        paramName: 'defaultPlaceId',
        source: 'property'
      });
      expect(extractPlaceIdFromSearch('')).toEqual({
        placeId: '',
        paramName: '',
        source: 'none'
      });
    });
  });

  describe('parseGraphUtcDate & getTodayUtcRange', () => {
    it('adiciona Z quando timeZone é UTC sem offset e preserva offset quando presente', () => {
      const utcParsed = parseGraphUtcDate({
        dateTime: '2026-06-15T14:30:00',
        timeZone: 'UTC'
      });
      expect(utcParsed?.toISOString()).toBe('2026-06-15T14:30:00.000Z');

      const offsetParsed = parseGraphUtcDate({
        dateTime: '2026-06-15T11:30:00-03:00',
        timeZone: 'E. South America Standard Time'
      });
      expect(offsetParsed?.toISOString()).toBe('2026-06-15T14:30:00.000Z');

      const zParsed = parseGraphUtcDate({
        dateTime: '2026-06-15T14:30:00Z',
        timeZone: 'UTC'
      });
      expect(zParsed?.toISOString()).toBe('2026-06-15T14:30:00.000Z');
      expect(parseGraphUtcDate(undefined)).toBeUndefined();
      expect(parseGraphUtcDate({ dateTime: 'invalid-date', timeZone: 'UTC' })).toBeUndefined();
    });

    it('retorna localDate YYYY-MM-DD e startUtc/endUtc sem milissegundos', () => {
      const range = getTodayUtcRange(new Date(2026, 5, 15, 12, 0, 0));
      expect(range.localDate).toBe('2026-06-15');
      expect(range.localDate).toMatch(/^\d{4}-\d{2}-\d{2}$/);
      expect(range.startUtc).toMatch(/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}Z$/);
      expect(range.endUtc).toMatch(/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2}Z$/);
      expect(range.startUtc).not.toContain('.');
      expect(range.endUtc).not.toContain('.');
      expect(new Date(range.endUtc).getTime() - new Date(range.startUtc).getTime()).toBe(
        86399 * 1000
      );
    });
  });

  describe('matchDeskReservation', () => {
    it('ignora eventos cancelados, declined, sem iCalUId ou com iCalUId igual ao eventId', () => {
      const events: IGraphCalendarEvent[] = [
        makeEvent({ id: 'evt-cancelled', iCalUId: 'ical-cancelled', isCancelled: true }),
        makeEvent({
          id: 'evt-declined',
          iCalUId: 'ical-declined',
          attendees: [
            {
              emailAddress: { address: DESK_MAILBOX },
              status: { response: 'declined' }
            }
          ]
        }),
        makeEvent({ id: 'evt-empty-ical', iCalUId: '   ' }),
        makeEvent({ id: 'evt-same-id', iCalUId: 'evt-same-id' }),
        makeEvent({
          id: 'evt-other-desk',
          iCalUId: 'ical-other',
          attendees: [
            {
              emailAddress: { address: OTHER_MAILBOX },
              status: { response: 'accepted' }
            }
          ]
        })
      ];

      expect(matchDeskReservation(events, DESK_MAILBOX, FIXED_NOW)).toEqual({});
    });

    it('faz match case-insensitive por attendee e locationUri, separando eventId de iCalUId', () => {
      const events: IGraphCalendarEvent[] = [
        makeEvent({
          id: 'evt-loc-active',
          iCalUId: '04000000-active-ical',
          attendees: [],
          location: {
            displayName: 'Mesa 101',
            locationUri: `MAILTO:${DESK_MAILBOX.toUpperCase()}`
          }
        })
      ];

      const match = matchDeskReservation(events, DESK_MAILBOX, FIXED_NOW);
      expect(match.activeBooking).toBeDefined();
      expect(match.activeBooking?.eventId).toBe('evt-loc-active');
      expect(match.activeBooking?.iCalUId).toBe('04000000-active-ical');
      expect(match.activeBooking?.eventId).not.toBe(match.activeBooking?.iCalUId);
    });

    it('classifica activeBooking, pendingAcceptanceBooking e upcomingBooking mais próximo', () => {
      const events: IGraphCalendarEvent[] = [
        makeEvent({
          id: 'evt-active',
          iCalUId: 'ical-active',
          attendees: [
            {
              emailAddress: { address: 'DESK-101@CONTOSO.COM' },
              status: { response: 'accepted' }
            }
          ]
        }),
        makeEvent({
          id: 'evt-pending',
          iCalUId: 'ical-pending',
          attendees: [
            {
              emailAddress: { address: DESK_MAILBOX },
              status: { response: 'tentativelyAccepted' }
            }
          ]
        }),
        makeEvent({
          id: 'evt-upcoming-late',
          iCalUId: 'ical-upcoming-late',
          start: { dateTime: '2026-06-15T18:00:00', timeZone: 'UTC' },
          end: { dateTime: '2026-06-15T19:00:00', timeZone: 'UTC' }
        }),
        makeEvent({
          id: 'evt-upcoming-soon',
          iCalUId: 'ical-upcoming-soon',
          start: { dateTime: '2026-06-15T15:00:00', timeZone: 'UTC' },
          end: { dateTime: '2026-06-15T16:00:00', timeZone: 'UTC' }
        })
      ];

      const match = matchDeskReservation(events, DESK_MAILBOX, FIXED_NOW);
      expect(match.activeBooking?.iCalUId).toBe('ical-active');
      expect(match.pendingAcceptanceBooking?.iCalUId).toBe('ical-pending');
      expect(match.upcomingBooking?.iCalUId).toBe('ical-upcoming-soon');
    });

    it('classifica response none como pendingAcceptanceBooking', () => {
      const events: IGraphCalendarEvent[] = [
        makeEvent({
          id: 'evt-none',
          iCalUId: 'ical-none',
          attendees: [
            {
              emailAddress: { address: DESK_MAILBOX },
              status: { response: 'none' }
            }
          ]
        })
      ];

      const match = matchDeskReservation(events, DESK_MAILBOX, FIXED_NOW);
      expect(match.activeBooking).toBeUndefined();
      expect(match.pendingAcceptanceBooking?.iCalUId).toBe('ical-none');
      expect(match.pendingAcceptanceBooking?.resourceResponse).toBe('none');
    });
  });

  describe('isLicensingError', () => {
    it('identifica erros de licenciamento MTSS / Shared Space / SKU / entitlement', () => {
      expect(isLicensingError({ message: 'Missing Teams Shared Space license' })).toBe(true);
      expect(isLicensingError({ code: 'MTSS_Required', message: 'Denied' })).toBe(true);
      expect(isLicensingError({ body: { error: { message: 'Valid SKU entitlement needed' } } })).toBe(
        true
      );
      expect(isLicensingError({ message: 'Licença necessária para o recurso' })).toBe(true);
    });

    it('retorna false para erros comuns não relacionados a licença', () => {
      expect(isLicensingError({ statusCode: 404, code: 'NotFound', message: 'Missing' })).toBe(
        false
      );
      expect(isLicensingError(new Error('Network timeout'))).toBe(false);
    });
  });
});

describe('PlacesHybridGraphService', () => {
  afterEach(() => {
    jest.useRealTimers();
  });

  describe('resolvePlaceContext', () => {
    it('resolve building para workLocation', async () => {
      const { client } = createMockGraphClient({
        get: (call) => {
          if (call.path === `/places/${BUILDING_ID}`) {
            return {
              '@odata.type': '#microsoft.graph.building',
              placeId: BUILDING_ID,
              displayName: 'Contoso HQ',
              address: { street: 'Av. Contoso, 100', city: 'São Paulo', state: 'SP' }
            };
          }
          throw new Error(`Unexpected GET ${call.path}`);
        }
      });

      const service = new PlacesHybridGraphService(client);
      const ctx = await service.resolvePlaceContext(BUILDING_ID);
      expect(ctx.mode).toBe('workLocation');
      expect(ctx.requestedType).toBe('building');
      expect(ctx.buildingPlaceId).toBe(BUILDING_ID);
      expect(ctx.buildingName).toBe('Contoso HQ');
      expect(ctx.addressText).toBe('Av. Contoso, 100, São Paulo - SP');
    });

    it('resolve floor para workLocation seguindo parentId até building', async () => {
      const { client } = createMockGraphClient({
        get: (call) => {
          if (call.path === `/places/${FLOOR_ID}`) {
            return {
              '@odata.type': '#microsoft.graph.floor',
              placeId: FLOOR_ID,
              displayName: 'Andar 3',
              parentId: BUILDING_ID
            };
          }
          if (call.path === `/places/${BUILDING_ID}`) {
            return {
              '@odata.type': '#microsoft.graph.building',
              placeId: BUILDING_ID,
              displayName: 'Contoso HQ'
            };
          }
          throw new Error(`Unexpected GET ${call.path}`);
        }
      });

      const service = new PlacesHybridGraphService(client);
      const ctx = await service.resolvePlaceContext(FLOOR_ID);
      expect(ctx.mode).toBe('workLocation');
      expect(ctx.requestedType).toBe('floor');
      expect(ctx.floorName).toBe('Andar 3');
      expect(ctx.buildingPlaceId).toBe(BUILDING_ID);
      expect(ctx.buildingName).toBe('Contoso HQ');
    });

    it('resolve desk reservável caminhando section -> floor -> building', async () => {
      const { client } = createMockGraphClient({
        get: (call) => {
          switch (call.path) {
            case `/places/${DESK_ID}`:
              return {
                '@odata.type': '#microsoft.graph.desk',
                placeId: DESK_ID,
                displayName: 'Mesa 101',
                parentId: SECTION_ID,
                mode: { '@odata.type': '#microsoft.graph.reservablePlaceMode' },
                mailboxDetails: { emailAddress: DESK_MAILBOX }
              };
            case `/places/${SECTION_ID}`:
              return {
                '@odata.type': '#microsoft.graph.section',
                placeId: SECTION_ID,
                displayName: 'Ala Norte',
                parentId: FLOOR_ID
              };
            case `/places/${FLOOR_ID}`:
              return {
                '@odata.type': '#microsoft.graph.floor',
                placeId: FLOOR_ID,
                displayName: 'Andar 3',
                parentId: BUILDING_ID
              };
            case `/places/${BUILDING_ID}`:
              return {
                '@odata.type': '#microsoft.graph.building',
                placeId: BUILDING_ID,
                displayName: 'Contoso HQ'
              };
            default:
              throw new Error(`Unexpected GET ${call.path}`);
          }
        }
      });

      const service = new PlacesHybridGraphService(client);
      const ctx = await service.resolvePlaceContext(DESK_ID);
      expect(ctx.mode).toBe('deskCheckIn');
      expect(ctx.requestedType).toBe('desk');
      expect(ctx.deskMailbox).toBe(DESK_MAILBOX);
      expect(ctx.sectionName).toBe('Ala Norte');
      expect(ctx.floorName).toBe('Andar 3');
      expect(ctx.buildingPlaceId).toBe(BUILDING_ID);
      expect(ctx.buildingName).toBe('Contoso HQ');
    });

    it('resolve desk em dropInPlaceMode para dropInDesk', async () => {
      const { client } = createMockGraphClient({
        get: (call) => {
          if (call.path === `/places/${DROPIN_DESK_ID}`) {
            return {
              '@odata.type': '#microsoft.graph.desk',
              placeId: DROPIN_DESK_ID,
              displayName: 'Mesa Livre 01',
              mode: { '@odata.type': '#microsoft.graph.dropInPlaceMode' }
            };
          }
          throw new Error(`Unexpected GET ${call.path}`);
        }
      });

      const service = new PlacesHybridGraphService(client);
      const ctx = await service.resolvePlaceContext(DROPIN_DESK_ID);
      expect(ctx.mode).toBe('dropInDesk');
      expect(ctx.requestedType).toBe('desk');
    });

    it('lança erro amigável para section', async () => {
      const { client } = createMockGraphClient({
        get: () => ({
          '@odata.type': '#microsoft.graph.section',
          placeId: SECTION_ID,
          displayName: 'Ala Norte'
        })
      });

      const service = new PlacesHybridGraphService(client);
      await expect(service.resolvePlaceContext(SECTION_ID)).rejects.toThrow(/seção\/setor/i);
    });
  });

  describe('Modo Escritório (Work Location)', () => {
    it('identifica quando já está em office no mesmo prédio', async () => {
      const { client } = createMockGraphClient({
        get: () => ({
          value: [{ workLocationType: 'office', placeId: BUILDING_ID }]
        })
      });

      const service = new PlacesHybridGraphService(client);
      const result = await service.evaluateWorkLocationState(BUILDING_ID, FIXED_NOW);
      expect(result.isCheckedInAtTarget).toBe(true);
      expect(result.occurrence?.placeId).toBe(BUILDING_ID);
    });

    it('envia POST setCurrentLocation e confirma na primeira releitura occurrencesView', async () => {
      const { client, calls } = createMockGraphClient({
        post: () => ({}),
        get: () => ({
          value: [{ workLocationType: 'office', placeId: BUILDING_ID }]
        })
      });

      const service = new PlacesHybridGraphService(client);
      const result = await service.submitWorkLocationCheckIn(BUILDING_ID, FIXED_NOW);

      expect(result.isCheckedInAtTarget).toBe(true);
      const postCalls = calls.filter((c) => c.method === 'POST');
      const getCalls = calls.filter((c) => c.method === 'GET');
      expect(postCalls).toHaveLength(1);
      expect(postCalls[0].path).toBe(
        '/me/settings/workHoursAndLocations/occurrences/setCurrentLocation'
      );
      expect(postCalls[0].body).toEqual({
        workLocationType: 'office',
        placeId: BUILDING_ID,
        updateScope: 'currentDay'
      });
      expect(getCalls).toHaveLength(1);
      expect(getCalls[0].path).toContain('/me/settings/workHoursAndLocations/occurrencesView(');
    });

    it('lida com propagação eventual fazendo 1 GET adicional e nunca repetindo o POST', async () => {
      jest.useFakeTimers();
      let getCount = 0;

      const { client, calls } = createMockGraphClient({
        post: () => ({}),
        get: () => {
          getCount++;
          if (getCount === 1) {
            return { value: [{ workLocationType: 'office', placeId: OTHER_BUILDING_ID }] };
          }
          return { value: [{ workLocationType: 'office', placeId: BUILDING_ID }] };
        }
      });

      const service = new PlacesHybridGraphService(client);
      const promise = service.submitWorkLocationCheckIn(BUILDING_ID, FIXED_NOW);
      await jest.runAllTimersAsync();
      const result = await promise;

      expect(result.isCheckedInAtTarget).toBe(true);
      expect(calls.filter((c) => c.method === 'POST')).toHaveLength(1);
      expect(calls.filter((c) => c.method === 'GET')).toHaveLength(2);
    });
  });

  describe('Modo Estação de Trabalho (Desk Check-In)', () => {
    it('Cenário A: reserva ativa + GET checkIns 404 -> ready e submit POST usa calendarEventId = iCalUId', async () => {
      const activeEvent = makeEvent({
        id: 'graph-event-id-999',
        iCalUId: '04000000-ical-uid-999'
      });
      let posted = false;

      const { client, calls } = createMockGraphClient({
        get: (call) => {
          if (call.path === '/me/calendarView') {
            return { value: [activeEvent] };
          }
          if (call.path === `/places/${DESK_ID}/checkIns/${encodeURIComponent(activeEvent.iCalUId!)}`) {
            if (!posted) {
              throw Object.assign(new Error('Check-in not found'), {
                statusCode: 404,
                code: 'NotFound'
              });
            }
            return {
              calendarEventId: activeEvent.iCalUId,
              createdDateTime: '2026-06-15T14:01:00Z',
              checkInMethod: 'manual'
            };
          }
          if (call.path.startsWith('/me/settings/workHoursAndLocations/occurrencesView(')) {
            return { value: [{ workLocationType: 'office', placeId: BUILDING_ID }] };
          }
          throw new Error(`Unexpected GET ${call.path}`);
        },
        post: (call) => {
          if (call.path === `/places/${DESK_ID}/checkIns`) {
            posted = true;
            return {};
          }
          if (call.path === '/me/settings/workHoursAndLocations/occurrences/setCurrentLocation') {
            return {};
          }
          throw new Error(`Unexpected POST ${call.path}`);
        }
      });

      const service = new PlacesHybridGraphService(client);
      const place = makeDeskContext();

      const evalResult = await service.evaluateDeskState(place, FIXED_NOW);
      expect(evalResult.state).toBe('scenarioA_ready');
      expect(evalResult.activeBooking?.eventId).toBe('graph-event-id-999');
      expect(evalResult.activeBooking?.iCalUId).toBe('04000000-ical-uid-999');

      const submitResult = await service.submitDeskCheckIn(
        place,
        activeEvent.iCalUId!,
        true,
        FIXED_NOW
      );

      expect(submitResult.confirmed).toBe(true);
      expect(submitResult.evaluation.state).toBe('scenarioD_alreadyCheckedIn');
      expect(submitResult.claim?.calendarEventId).toBe('04000000-ical-uid-999');
      expect(submitResult.officeLocationUpdated).toBe(true);

      const deskPostCalls = calls.filter(
        (c) => c.method === 'POST' && c.path === `/places/${DESK_ID}/checkIns`
      );
      expect(deskPostCalls).toHaveLength(1);
      expect(deskPostCalls[0].body).toEqual({
        '@odata.type': '#microsoft.graph.checkInClaim',
        calendarEventId: '04000000-ical-uid-999',
        checkInMethod: 'manual'
      });
      expect(JSON.stringify(deskPostCalls[0].body)).not.toContain('graph-event-id-999');
    });

    it('Cenário B: sem reserva própria e getSchedule availabilityView "0" -> scenarioB_noBookingFree', async () => {
      const { client } = createMockGraphClient({
        get: (call) => {
          if (call.path === '/me/calendarView') {
            return { value: [] };
          }
          throw new Error(`Unexpected GET ${call.path}`);
        },
        post: (call) => {
          if (call.path === '/me/calendar/getSchedule') {
            return { value: [{ availabilityView: '0' }] };
          }
          throw new Error(`Unexpected POST ${call.path}`);
        }
      });

      const service = new PlacesHybridGraphService(client);
      const result = await service.evaluateDeskState(makeDeskContext(), FIXED_NOW);
      expect(result.state).toBe('scenarioB_noBookingFree');
      expect(result.availabilityView).toBe('0');
    });

    it('Cenário C: ocupado por terceiro retorna scenarioC_occupiedByOther sem vazamento de PII', async () => {
      const { client } = createMockGraphClient({
        get: (call) => {
          if (call.path === '/me/calendarView') {
            return { value: [] };
          }
          throw new Error(`Unexpected GET ${call.path}`);
        },
        post: (call) => {
          if (call.path === '/me/calendar/getSchedule') {
            return {
              value: [
                {
                  availabilityView: '2',
                  scheduleItems: [
                    {
                      subject: 'SECRET',
                      organizer: {
                        emailAddress: {
                          name: 'Alice',
                          address: 'alice@contoso.com'
                        }
                      }
                    }
                  ]
                }
              ]
            };
          }
          throw new Error(`Unexpected POST ${call.path}`);
        }
      });

      const service = new PlacesHybridGraphService(client);
      const result = await service.evaluateDeskState(makeDeskContext(), FIXED_NOW);
      expect(result.state).toBe('scenarioC_occupiedByOther');
      expect(result.availabilityView).toBe('2');

      const serialized = JSON.stringify(result);
      expect(serialized).not.toContain('SECRET');
      expect(serialized).not.toContain('Alice');
      expect(serialized).not.toContain('alice@contoso.com');
    });

    it('Cenário D: GET checkIns 200 -> scenarioD_alreadyCheckedIn e submit não faz POST duplicado', async () => {
      const activeEvent = makeEvent({
        id: 'graph-event-id-d',
        iCalUId: '04000000-ical-uid-d'
      });

      const { client, calls } = createMockGraphClient({
        get: (call) => {
          if (call.path === '/me/calendarView') {
            return { value: [activeEvent] };
          }
          if (call.path === `/places/${DESK_ID}/checkIns/${encodeURIComponent(activeEvent.iCalUId!)}`) {
            return {
              calendarEventId: activeEvent.iCalUId,
              createdDateTime: '2026-06-15T13:50:00Z',
              checkInMethod: 'manual'
            };
          }
          throw new Error(`Unexpected GET ${call.path}`);
        },
        post: () => {
          throw new Error('Não deve executar POST duplicado no cenário D');
        }
      });

      const service = new PlacesHybridGraphService(client);
      const place = makeDeskContext();

      const evalResult = await service.evaluateDeskState(place, FIXED_NOW);
      expect(evalResult.state).toBe('scenarioD_alreadyCheckedIn');
      expect(evalResult.existingClaim?.calendarEventId).toBe('04000000-ical-uid-d');

      const submitResult = await service.submitDeskCheckIn(
        place,
        activeEvent.iCalUId!,
        false,
        FIXED_NOW
      );
      expect(submitResult.confirmed).toBe(true);
      expect(submitResult.officeLocationUpdated).toBe(false);
      expect(calls.filter((c) => c.method === 'POST')).toHaveLength(0);
    });

    it('retorna dropInMode, upcomingToday e pendingResourceAccept nos estados correspondentes', async () => {
      const dropInService = new PlacesHybridGraphService(createMockGraphClient({}).client);
      const dropInResult = await dropInService.evaluateDeskState(
        makeDeskContext({ requestedPlaceId: DROPIN_DESK_ID, mode: 'dropInDesk' }),
        FIXED_NOW
      );
      expect(dropInResult.state).toBe('dropInMode');

      const upcomingEvent = makeEvent({
        id: 'evt-up',
        iCalUId: 'ical-up',
        start: { dateTime: '2026-06-15T16:00:00', timeZone: 'UTC' },
        end: { dateTime: '2026-06-15T18:00:00', timeZone: 'UTC' }
      });
      const upcomingService = new PlacesHybridGraphService(
        createMockGraphClient({
          get: () => ({ value: [upcomingEvent] })
        }).client
      );
      const upcomingResult = await upcomingService.evaluateDeskState(makeDeskContext(), FIXED_NOW);
      expect(upcomingResult.state).toBe('upcomingToday');
      expect(upcomingResult.upcomingBooking?.iCalUId).toBe('ical-up');

      const pendingEvent = makeEvent({
        id: 'evt-pend',
        iCalUId: 'ical-pend',
        attendees: [
          {
            emailAddress: { address: DESK_MAILBOX },
            status: { response: 'tentativelyAccepted' }
          }
        ]
      });
      const pendingService = new PlacesHybridGraphService(
        createMockGraphClient({
          get: () => ({ value: [pendingEvent] })
        }).client
      );
      const pendingResult = await pendingService.evaluateDeskState(makeDeskContext(), FIXED_NOW);
      expect(pendingResult.state).toBe('pendingResourceAccept');
      expect(pendingResult.pendingAcceptanceBooking?.iCalUId).toBe('ical-pend');
    });
  });
});
