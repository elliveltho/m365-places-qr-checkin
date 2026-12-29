import { Version } from '@microsoft/sp-core-library';
import {
  type IPropertyPaneConfiguration,
  PropertyPaneTextField
} from '@microsoft/sp-property-pane';
import { BaseClientSideWebPart } from '@microsoft/sp-webpart-base';
import { escape } from '@microsoft/sp-lodash-subset';

import styles from './OfficeCheckInWebPart.module.scss';
import {
  type IDeskCheckInEvaluation,
  type IGraphUserProfile,
  type IResolvedPlaceContext,
  type IWorkLocationEvaluation,
  PlacesHybridGraphService,
  extractPlaceIdFromSearch,
  getFriendlyGraphErrorMessage,
  isLicensingError,
  isThrottlingOrUnavailableError,
  isValidPlaceId
} from './services/PlacesHybridGraphService';

export interface IOfficeCheckInWebPartProps {
  defaultPlaceId: string;
  placesPortalUrl: string;
}

type LocaleKey = 'pt' | 'en';
type ViewTone = 'info' | 'success' | 'warning' | 'error';

interface IGraphErrorShape {
  statusCode?: number;
  status?: number;
  code?: string;
  message?: string;
  retryAfterSeconds?: number;
}

interface IUIStrings {
  badgeDefault: string;
  badgeOffice: string;
  badgeDesk: string;
  badgeRoom: string;
  titleDefault: string;
  titleOffice: string;
  titleDesk: string;
  titleRoom: string;
  subtitleDefault: string;
  subtitleOffice: string;
  subtitleDesk: string;
  subtitleRoom: string;
  subtitleDropIn: string;
  subtitleDropInRoom: string;
  statusValidating: string;
  statusMissingPlaceId: string;
  statusInvalidPlaceId: (paramName: string) => string;
  statusSubmittingOffice: string;
  statusSubmittingDesk: string;
  statusSubmittingRoom: string;
  statusOfficeReady: string;
  statusOfficeAlready: string;
  statusOfficeConfirmed: string;
  statusOfficeUnconfirmed: string;
  statusDeskReady: string;
  statusRoomReady: string;
  statusDeskAlready: string;
  statusRoomAlready: string;
  statusDeskConfirmed: string;
  statusRoomConfirmed: string;
  statusDeskConfirmedWithOffice: string;
  statusRoomConfirmedWithOffice: string;
  statusDeskConfirmedOfficeFailed: string;
  statusRoomConfirmedOfficeFailed: string;
  statusDeskUnconfirmed: string;
  statusDeskFreeNoBooking: string;
  statusRoomFreeNoBooking: string;
  statusDeskOccupiedByOther: string;
  statusRoomOccupiedByOther: string;
  statusDeskUpcoming: string;
  statusRoomUpcoming: string;
  statusDeskPendingAccept: string;
  statusDropInInfo: string;
  statusDropInRoomInfo: string;
  statusDropInWithBuilding: string;
  statusDropInRoomWithBuilding: string;
  statusDropInNoBuilding: string;
  statusDropInRoomNoBuilding: string;
  statusDropInAlreadyAtBuilding: string;
  statusDropInRoomAlreadyAtBuilding: string;
  statusLicensingError: string;
  statusRoomLicensingError: string;
  errorAccessDenied: (statusCode: number) => string;
  errorNotFound: string;
  errorThrottled: (retryAfterSeconds?: number) => string;
  errorUnavailable: (retryAfterSeconds?: number) => string;
  errorGeneric: string;
  labelBuilding: string;
  labelFloorQr: string;
  labelDesk: string;
  labelRoom: string;
  labelUser: string;
  labelCurrentLocation: (localDate: string) => string;
  labelActiveBooking: string;
  labelUpcomingBooking: string;
  labelPendingBooking: string;
  labelExistingClaim: string;
  labelCheckInMethod: string;
  labelRegisteredAt: string;
  labelAlsoUpdateOffice: string;
  locationNoneTitle: string;
  locationNoneDetail: string;
  locationOfficeSame: (buildingName: string) => string;
  locationOfficeOther: string;
  locationRemote: string;
  locationUnspecified: string;
  locationWindowPrefix: (range: string) => string;
  locationTodayFallback: string;
  locationRemoteFallback: string;
  locationUnspecifiedFallback: string;
  btnOfficeCheckIn: string;
  btnDeskCheckIn: string;
  btnRoomCheckIn: string;
  btnDropInPresence: string;
  btnSubmitting: string;
  btnConfirmed: string;
  btnRefresh: string;
  btnOpenPlaces: string;
  footnoteOffice: string;
  footnoteDesk: string;
  propPageDescription: string;
  propGroupName: string;
  propDefaultPlaceIdLabel: string;
  propDefaultPlaceIdError: string;
  propPlacesPortalUrlLabel: string;
  propPlacesPortalUrlError: string;
}

const DEFAULT_PLACES_PORTAL_URL: string = 'https://places.cloud.microsoft';
const RETRY_AFTER_SECONDS_REGEX: RegExp = /(\d+)\s*segundo/i;
const THROTTLING_ERROR_CODES: ReadonlyArray<string> = [
  'activitylimitreached',
  'throttledrequest',
  'toomanyrequests'
];

const UI_STRINGS: Record<LocaleKey, IUIStrings> = {
  pt: {
    badgeDefault: 'Microsoft Places · Check-In',
    badgeOffice: 'Microsoft Places · Escritório',
    badgeDesk: 'Microsoft Places · Estação de Trabalho',
    badgeRoom: 'Microsoft Places · Sala',
    titleDefault: 'Check-in no Microsoft Places',
    titleOffice: 'Check-in no Escritório',
    titleDesk: 'Check-in na Estação de Trabalho',
    titleRoom: 'Check-in na Sala',
    subtitleDefault: 'Identificação automática do local (prédio, andar, mesa ou sala) via QR Code.',
    subtitleOffice: 'Atualize sua localização de trabalho de hoje sem custo adicional de licença.',
    subtitleDesk: 'Valide sua reserva ativa e confirme o check-in da estação no Microsoft Places.',
    subtitleRoom: 'Valide sua reserva ativa e confirme o check-in da sala no Microsoft Places.',
    subtitleDropIn: 'Estação de uso livre (drop-in), sem reserva obrigatória.',
    subtitleDropInRoom: 'Sala de uso livre (drop-in), sem reserva obrigatória.',
    statusValidating: 'Validando local e consultando seu status atual no Microsoft Graph...',
    statusMissingPlaceId: 'Parâmetro de local ausente na URL (?placeId=, ?predio=, ?mesa= ou ?local=). Escaneie o QR Code oficial do Microsoft Places.',
    statusInvalidPlaceId: (paramName: string) =>
      `O parâmetro ?${paramName}= informado não possui um identificador UUID válido.`,
    statusSubmittingOffice: 'Registrando check-in no escritório e confirmando estado no Microsoft Graph...',
    statusSubmittingDesk: 'Registrando check-in na estação e confirmando estado no Microsoft Graph...',
    statusSubmittingRoom: 'Registrando check-in na sala e confirmando estado no Microsoft Graph...',
    statusOfficeReady: 'Confirme abaixo para atualizar sua localização de trabalho de hoje para este prédio.',
    statusOfficeAlready: 'Você já está registrado no escritório neste prédio para o dia de hoje.',
    statusOfficeConfirmed: 'Check-in confirmado! Sua localização de trabalho de hoje foi atualizada para este prédio no Microsoft Places.',
    statusOfficeUnconfirmed: 'A solicitação foi enviada, mas a releitura ainda não confirmou o novo local. Clique em "Atualizar status" para conferir.',
    statusDeskReady: 'Reserva ativa encontrada! Confirme abaixo para registrar seu check-in nesta estação.',
    statusRoomReady: 'Reserva ativa encontrada! Confirme abaixo para registrar seu check-in nesta sala.',
    statusDeskAlready: 'Check-in já confirmado para a sua reserva ativa nesta estação.',
    statusRoomAlready: 'Check-in já confirmado para a sua reserva ativa nesta sala.',
    statusDeskConfirmed: 'Check-in na estação confirmado com sucesso no Microsoft Places!',
    statusRoomConfirmed: 'Check-in na sala confirmado com sucesso no Microsoft Places!',
    statusDeskConfirmedWithOffice: 'Check-in na estação confirmado e localização de trabalho de hoje atualizada para este prédio!',
    statusRoomConfirmedWithOffice: 'Check-in na sala confirmado e localização de trabalho de hoje atualizada para este prédio!',
    statusDeskConfirmedOfficeFailed: 'Check-in na estação confirmado! Porém, não foi possível atualizar sua localização de trabalho do dia.',
    statusRoomConfirmedOfficeFailed: 'Check-in na sala confirmado! Porém, não foi possível atualizar sua localização de trabalho do dia.',
    statusDeskUnconfirmed: 'A solicitação de check-in foi enviada, mas a releitura ainda não confirmou o registro. Clique em "Atualizar status" para conferir.',
    statusDeskFreeNoBooking: 'Você não possui reserva ativa para esta estação agora, mas ela está livre no momento.',
    statusRoomFreeNoBooking: 'Você não possui reserva ativa para esta sala agora, mas ela está livre no momento.',
    statusDeskOccupiedByOther: 'Esta estação está ocupada por outro colaborador no momento. Escolha outra estação disponível ou verifique no Microsoft Places.',
    statusRoomOccupiedByOther: 'Esta sala está ocupada por outro colaborador no momento. Escolha outra sala disponível ou verifique no Microsoft Places.',
    statusDeskUpcoming: 'Você possui uma reserva agendada para hoje mais tarde nesta estação. Retorne dentro da janela ativa para fazer o check-in.',
    statusRoomUpcoming: 'Você possui uma reserva agendada para hoje mais tarde nesta sala. Retorne dentro da janela ativa para fazer o check-in.',
    statusDeskPendingAccept: 'Sua reserva está aguardando confirmação automática do recurso. Aguarde alguns instantes e clique em "Atualizar status".',
    statusDropInInfo: 'Esta estação é de uso livre (drop-in) e não exige reserva nem check-in de mesa.',
    statusDropInRoomInfo: 'Esta sala é de uso livre (drop-in) e não exige reserva nem check-in de sala.',
    statusDropInWithBuilding: 'Esta estação é de uso livre (drop-in), sem reserva obrigatória. Você pode registrar sua presença no prédio para hoje abaixo.',
    statusDropInRoomWithBuilding: 'Esta sala é de uso livre (drop-in), sem reserva obrigatória. Você pode registrar sua presença no prédio para hoje abaixo.',
    statusDropInNoBuilding: 'Esta estação é de uso livre (drop-in), sem reserva obrigatória. Não há prédio vinculado para registrar presença automática.',
    statusDropInRoomNoBuilding: 'Esta sala é de uso livre (drop-in), sem reserva obrigatória. Não há prédio vinculado para registrar presença automática.',
    statusDropInAlreadyAtBuilding: 'Estação de uso livre (drop-in). Sua presença neste prédio já está registrada para hoje.',
    statusDropInRoomAlreadyAtBuilding: 'Sala de uso livre (drop-in). Sua presença neste prédio já está registrada para hoje.',
    statusLicensingError: 'Não foi possível concluir o check-in de mesa devido a licenciamento ou permissão de recurso (Microsoft Teams Shared Space / MTSS). Verifique com o administrador se a licença comercial está atribuída ou utilize o QR Code do prédio/andar (custo zero via Work Location).',
    statusRoomLicensingError: 'Não foi possível concluir o check-in na sala devido a licenciamento ou permissão de recurso (Microsoft Teams Shared Space / MTSS). Verifique com o administrador se a licença comercial está atribuída ou utilize o QR Code do prédio/andar (custo zero via Work Location).',
    errorAccessDenied: (statusCode: number) =>
      `Acesso negado pelo Microsoft Graph (HTTP ${statusCode}). Verifique se as permissões User.Read, Calendars.ReadWrite e Place.Read.All foram aprovadas pelo administrador do SharePoint Online.`,
    errorNotFound: 'Local não encontrado no Microsoft Places (HTTP 404). Verifique o QR Code escaneado.',
    errorThrottled: (retryAfterSeconds?: number) =>
      retryAfterSeconds !== undefined
        ? `O Microsoft Graph limitou temporariamente as requisições (429). Aguarde cerca de ${retryAfterSeconds} segundo(s) e tente novamente.`
        : 'O Microsoft Graph limitou temporariamente as requisições (429). Aguarde alguns instantes e tente novamente.',
    errorUnavailable: (retryAfterSeconds?: number) =>
      retryAfterSeconds !== undefined
        ? `O serviço do Microsoft Graph está temporariamente indisponível (503). Aguarde cerca de ${retryAfterSeconds} segundo(s) e tente novamente.`
        : 'O serviço do Microsoft Graph está temporariamente indisponível (503). Aguarde alguns instantes e tente novamente.',
    errorGeneric: 'Não foi possível concluir a comunicação com o Microsoft Graph. Tente novamente.',
    labelBuilding: 'Prédio validado no Microsoft Places',
    labelFloorQr: 'Andar do QR Code',
    labelDesk: 'Estação de trabalho',
    labelRoom: 'Sala',
    labelUser: 'Usuário autenticado',
    labelCurrentLocation: (localDate: string) => `Localização atual (${localDate})`,
    labelActiveBooking: 'Sua reserva ativa',
    labelUpcomingBooking: 'Próxima reserva hoje',
    labelPendingBooking: 'Reserva aguardando aceite',
    labelExistingClaim: 'Registro de check-in confirmado',
    labelCheckInMethod: 'Método',
    labelRegisteredAt: 'Registrado em',
    labelAlsoUpdateOffice: 'Também atualizar minha localização de hoje para este prédio (Work Location)',
    locationNoneTitle: 'Não definida hoje',
    locationNoneDetail: 'Nenhuma ocorrência encontrada para a data atual.',
    locationOfficeSame: (buildingName: string) => `Escritório — ${buildingName}`,
    locationOfficeOther: 'Escritório (outro local)',
    locationRemote: 'Remoto',
    locationUnspecified: 'Não especificada',
    locationWindowPrefix: (range: string) => `Janela registrada: ${range}`,
    locationTodayFallback: 'Localização registrada para hoje.',
    locationRemoteFallback: 'Localização registrada como remoto hoje.',
    locationUnspecifiedFallback: 'Nenhuma localização específica definida hoje.',
    btnOfficeCheckIn: 'Confirmar check-in no escritório',
    btnDeskCheckIn: 'Confirmar check-in na mesa',
    btnRoomCheckIn: 'Confirmar check-in na sala',
    btnDropInPresence: 'Registrar presença no prédio hoje',
    btnSubmitting: 'Registrando...',
    btnConfirmed: 'Check-in confirmado',
    btnRefresh: 'Atualizar status',
    btnOpenPlaces: 'Abrir Microsoft Places para reservar',
    footnoteOffice: 'O QR Code identifica apenas o local e não comprova presença física infalsificável. Nenhuma alteração é feita automaticamente ao abrir esta página.',
    footnoteDesk: 'Dados de ocupação de terceiros nunca são exibidos. Nenhuma alteração é feita automaticamente ao abrir esta página.',
    propPageDescription: 'Configurações opcionais de fallback para o check-in via QR Code no Microsoft Places.',
    propGroupName: 'Local padrão e portal',
    propDefaultPlaceIdLabel: 'PlaceId padrão (UUID, opcional)',
    propDefaultPlaceIdError: 'Informe um UUID válido ou deixe em branco.',
    propPlacesPortalUrlLabel: 'URL do portal Microsoft Places (https://)',
    propPlacesPortalUrlError: 'A URL deve começar com https://.'
  },
  en: {
    badgeDefault: 'Microsoft Places · Check-In',
    badgeOffice: 'Microsoft Places · Office',
    badgeDesk: 'Microsoft Places · Desk',
    badgeRoom: 'Microsoft Places · Room',
    titleDefault: 'Microsoft Places Check-In',
    titleOffice: 'Office Check-In',
    titleDesk: 'Desk Check-In',
    titleRoom: 'Room Check-In',
    subtitleDefault: 'Automatic detection of building, floor, desk, or room via QR Code.',
    subtitleOffice: 'Update your work location for today at no extra license cost.',
    subtitleDesk: 'Verify your active booking and confirm your desk check-in in Microsoft Places.',
    subtitleRoom: 'Verify your active booking and confirm your room check-in in Microsoft Places.',
    subtitleDropIn: 'Drop-in workstation, no reservation required.',
    subtitleDropInRoom: 'Drop-in room, no reservation required.',
    statusValidating: 'Validating location and checking your current status in Microsoft Graph...',
    statusMissingPlaceId: 'Missing location parameter in URL (?placeId=, ?predio=, ?mesa=, or ?local=). Scan the official Microsoft Places QR Code.',
    statusInvalidPlaceId: (paramName: string) =>
      `The ?${paramName}= parameter is not a valid UUID identifier.`,
    statusSubmittingOffice: 'Registering office check-in and confirming state in Microsoft Graph...',
    statusSubmittingDesk: 'Registering desk check-in and confirming state in Microsoft Graph...',
    statusSubmittingRoom: 'Registering room check-in and confirming state in Microsoft Graph...',
    statusOfficeReady: 'Confirm below to update your work location for today to this building.',
    statusOfficeAlready: 'You are already checked in at this building for today.',
    statusOfficeConfirmed: 'Check-in confirmed! Your work location for today has been updated to this building in Microsoft Places.',
    statusOfficeUnconfirmed: 'The request was sent, but re-reading did not confirm the new location yet. Click "Refresh status" to verify.',
    statusDeskReady: 'Active reservation found! Confirm below to complete your desk check-in.',
    statusRoomReady: 'Active reservation found! Confirm below to complete your room check-in.',
    statusDeskAlready: 'Check-in is already confirmed for your active reservation at this desk.',
    statusRoomAlready: 'Check-in is already confirmed for your active reservation in this room.',
    statusDeskConfirmed: 'Desk check-in confirmed successfully in Microsoft Places!',
    statusRoomConfirmed: 'Room check-in confirmed successfully in Microsoft Places!',
    statusDeskConfirmedWithOffice: 'Desk check-in confirmed and your work location for today was updated to this building!',
    statusRoomConfirmedWithOffice: 'Room check-in confirmed and your work location for today was updated to this building!',
    statusDeskConfirmedOfficeFailed: 'Desk check-in confirmed! However, your work location for today could not be updated.',
    statusRoomConfirmedOfficeFailed: 'Room check-in confirmed! However, your work location for today could not be updated.',
    statusDeskUnconfirmed: 'The check-in request was sent, but re-reading did not confirm the claim yet. Click "Refresh status" to verify.',
    statusDeskFreeNoBooking: 'You do not have an active booking for this desk right now, and it is currently free.',
    statusRoomFreeNoBooking: 'You do not have an active booking for this room right now, and it is currently free.',
    statusDeskOccupiedByOther: 'This desk is currently occupied by another colleague. Choose another available desk or check Microsoft Places.',
    statusRoomOccupiedByOther: 'This room is currently occupied by another colleague. Choose another available room or check Microsoft Places.',
    statusDeskUpcoming: 'You have an upcoming reservation later today for this desk. Return during the active time window to check in.',
    statusRoomUpcoming: 'You have an upcoming reservation later today for this room. Return during the active time window to check in.',
    statusDeskPendingAccept: 'Your reservation is still pending automatic confirmation from the resource. Wait a moment and click "Refresh status".',
    statusDropInInfo: 'This desk is drop-in and does not require a booking or desk check-in.',
    statusDropInRoomInfo: 'This room is drop-in and does not require a booking or room check-in.',
    statusDropInWithBuilding: 'This desk is drop-in (no booking required). You can register your building presence for today below.',
    statusDropInRoomWithBuilding: 'This room is drop-in (no booking required). You can register your building presence for today below.',
    statusDropInNoBuilding: 'This desk is drop-in (no booking required). No parent building is linked to register office presence.',
    statusDropInRoomNoBuilding: 'This room is drop-in (no booking required). No parent building is linked to register office presence.',
    statusDropInAlreadyAtBuilding: 'Drop-in desk. Your presence at this building is already registered for today.',
    statusDropInRoomAlreadyAtBuilding: 'Drop-in room. Your presence at this building is already registered for today.',
    statusLicensingError: 'Desk check-in could not be completed due to licensing or resource entitlement (Microsoft Teams Shared Space / MTSS). Ask your administrator to verify the commercial license or use the building/floor QR Code (zero extra cost via Work Location).',
    statusRoomLicensingError: 'Room check-in could not be completed due to licensing or resource entitlement (Microsoft Teams Shared Space / MTSS). Ask your administrator to verify the commercial license or use the building/floor QR Code (zero extra cost via Work Location).',
    errorAccessDenied: (statusCode: number) =>
      `Access denied by Microsoft Graph (HTTP ${statusCode}). Verify that User.Read, Calendars.ReadWrite, and Place.Read.All have been approved by the SharePoint Online administrator.`,
    errorNotFound: 'Location not found in Microsoft Places (HTTP 404). Please check the scanned QR Code.',
    errorThrottled: (retryAfterSeconds?: number) =>
      retryAfterSeconds !== undefined
        ? `Microsoft Graph temporarily throttled requests (429). Wait about ${retryAfterSeconds} second(s) and try again.`
        : 'Microsoft Graph temporarily throttled requests (429). Wait a moment and try again.',
    errorUnavailable: (retryAfterSeconds?: number) =>
      retryAfterSeconds !== undefined
        ? `Microsoft Graph is temporarily unavailable (503). Wait about ${retryAfterSeconds} second(s) and try again.`
        : 'Microsoft Graph is temporarily unavailable (503). Wait a moment and try again.',
    errorGeneric: 'Could not complete communication with Microsoft Graph. Please try again.',
    labelBuilding: 'Validated building in Microsoft Places',
    labelFloorQr: 'QR Code floor',
    labelDesk: 'Workstation',
    labelRoom: 'Room',
    labelUser: 'Signed-in user',
    labelCurrentLocation: (localDate: string) => `Current location (${localDate})`,
    labelActiveBooking: 'Your active booking',
    labelUpcomingBooking: 'Upcoming booking today',
    labelPendingBooking: 'Booking pending acceptance',
    labelExistingClaim: 'Confirmed check-in claim',
    labelCheckInMethod: 'Method',
    labelRegisteredAt: 'Registered at',
    labelAlsoUpdateOffice: 'Also update my work location for today to this building (Work Location)',
    locationNoneTitle: 'Not set today',
    locationNoneDetail: 'No occurrence found for the current date.',
    locationOfficeSame: (buildingName: string) => `Office — ${buildingName}`,
    locationOfficeOther: 'Office (another location)',
    locationRemote: 'Remote',
    locationUnspecified: 'Unspecified',
    locationWindowPrefix: (range: string) => `Recorded window: ${range}`,
    locationTodayFallback: 'Location recorded for today.',
    locationRemoteFallback: 'Location recorded as remote today.',
    locationUnspecifiedFallback: 'No specific location set for today.',
    btnOfficeCheckIn: 'Confirm office check-in',
    btnDeskCheckIn: 'Confirm desk check-in',
    btnRoomCheckIn: 'Confirm room check-in',
    btnDropInPresence: 'Register presence at building today',
    btnSubmitting: 'Submitting...',
    btnConfirmed: 'Check-in confirmed',
    btnRefresh: 'Refresh status',
    btnOpenPlaces: 'Open Microsoft Places to book',
    footnoteOffice: 'The QR Code identifies the location only and does not prove physical presence. No changes are made automatically on page load.',
    footnoteDesk: 'Other colleagues’ details are never displayed. No changes are made automatically on page load.',
    propPageDescription: 'Optional fallback configuration for Microsoft Places QR Check-In.',
    propGroupName: 'Default location and portal',
    propDefaultPlaceIdLabel: 'Default PlaceId (UUID, optional)',
    propDefaultPlaceIdError: 'Enter a valid UUID or leave empty.',
    propPlacesPortalUrlLabel: 'Microsoft Places portal URL (https://)',
    propPlacesPortalUrlError: 'The URL must start with https://.'
  }
};

function padTwoDigits(n: number): string {
  return n < 10 ? `0${n}` : `${n}`;
}

function validateHttpsUrl(raw: string | undefined): string | undefined {
  const candidate = (raw || '').trim();
  if (!candidate) {
    return undefined;
  }
  if (!/^https:\/\//i.test(candidate)) {
    return undefined;
  }
  try {
    const parsed = new URL(candidate);
    if (
      parsed.protocol === 'https:' &&
      Boolean(parsed.hostname) &&
      !parsed.username &&
      !parsed.password
    ) {
      return parsed.toString();
    }
    return undefined;
  } catch {
    return undefined;
  }
}

export default class OfficeCheckInWebPart extends BaseClientSideWebPart<IOfficeCheckInWebPartProps> {
  private _graphService: PlacesHybridGraphService | undefined;
  private _loading: boolean = true;
  private _fetchInFlight: boolean = false;
  private _submitting: boolean = false;
  private _errorState: boolean = false;
  private _tone: ViewTone = 'warning';
  private _message: string = '';

  private _user: IGraphUserProfile | undefined;
  private _place: IResolvedPlaceContext | undefined;
  private _workLocationEval: IWorkLocationEvaluation | undefined;
  private _deskEval: IDeskCheckInEvaluation | undefined;
  private _alsoUpdateOfficeLocation: boolean = true;
  private _justConfirmed: boolean = false;

  protected async onInit(): Promise<void> {
    await super.onInit();
    await this._loadData();
  }

  private _isRoomPlace(): boolean {
    return this._place?.requestedType === 'room';
  }

  private _isBusy(): boolean {
    return this._loading || this._fetchInFlight || this._submitting;
  }

  private _getLocale(): LocaleKey {
    const culture = this.context.pageContext?.cultureInfo?.currentUICultureName || 'pt-BR';
    return culture.toLowerCase().startsWith('en') ? 'en' : 'pt';
  }

  private _getStrings(): IUIStrings {
    return UI_STRINGS[this._getLocale()];
  }

  private _getSafePlacesPortalUrl(): string | undefined {
    const configured = (this.properties.placesPortalUrl || '').trim();
    if (!configured) {
      return DEFAULT_PLACES_PORTAL_URL;
    }
    return validateHttpsUrl(configured);
  }

  private _formatLocalTimeRange(startUtc: string, endUtc: string): string {
    const start = new Date(startUtc);
    const end = new Date(endUtc);
    if (isNaN(start.getTime()) || isNaN(end.getTime())) {
      return '';
    }
    const startLabel = `${padTwoDigits(start.getHours())}:${padTwoDigits(start.getMinutes())}`;
    const endLabel = `${padTwoDigits(end.getHours())}:${padTwoDigits(end.getMinutes())}`;
    return `${startLabel}–${endLabel}`;
  }

  private _formatLocalDateTime(isoString: string | undefined): string {
    if (!isoString) {
      return '';
    }
    const dt = new Date(isoString);
    if (isNaN(dt.getTime())) {
      return isoString;
    }
    const localeTag = this._getLocale() === 'en' ? 'en-US' : 'pt-BR';
    return dt.toLocaleString(localeTag, {
      year: 'numeric',
      month: '2-digit',
      day: '2-digit',
      hour: '2-digit',
      minute: '2-digit'
    });
  }

  private _formatFriendlyError(err: unknown): string {
    const s = this._getStrings();
    const isRoom = this._isRoomPlace();

    if (isLicensingError(err)) {
      return isRoom ? s.statusRoomLicensingError : s.statusLicensingError;
    }

    const graphErr = err as IGraphErrorShape | undefined;
    if (isThrottlingOrUnavailableError(err)) {
      const ptFriendly = getFriendlyGraphErrorMessage(err, s.errorGeneric);
      if (this._getLocale() === 'pt') {
        return ptFriendly;
      }

      const statusCode =
        typeof graphErr?.statusCode === 'number'
          ? graphErr.statusCode
          : typeof graphErr?.status === 'number'
            ? graphErr.status
            : undefined;
      const normalizedCode = (graphErr?.code || '').trim().toLowerCase();
      const isThrottling =
        statusCode === 429 || THROTTLING_ERROR_CODES.indexOf(normalizedCode) >= 0;

      let retryAfterSeconds: number | undefined;
      if (
        typeof graphErr?.retryAfterSeconds === 'number' &&
        isFinite(graphErr.retryAfterSeconds) &&
        graphErr.retryAfterSeconds > 0
      ) {
        retryAfterSeconds = Math.ceil(graphErr.retryAfterSeconds);
      } else {
        const match = RETRY_AFTER_SECONDS_REGEX.exec(ptFriendly);
        if (match && match[1]) {
          const parsedSeconds = Number(match[1]);
          if (isFinite(parsedSeconds) && parsedSeconds > 0) {
            retryAfterSeconds = parsedSeconds;
          }
        }
      }

      return isThrottling
        ? s.errorThrottled(retryAfterSeconds)
        : s.errorUnavailable(retryAfterSeconds);
    }

    const statusCode =
      typeof graphErr?.statusCode === 'number'
        ? graphErr.statusCode
        : typeof graphErr?.status === 'number'
          ? graphErr.status
          : undefined;
    if (statusCode === 401 || statusCode === 403) {
      return s.errorAccessDenied(statusCode);
    }
    if (statusCode === 404) {
      return s.errorNotFound;
    }
    return getFriendlyGraphErrorMessage(err, s.errorGeneric);
  }

  private async _ensureGraphService(): Promise<PlacesHybridGraphService> {
    if (!this._graphService) {
      const client = await this.context.msGraphClientFactory.getClient('3');
      this._graphService = new PlacesHybridGraphService(client);
    }
    return this._graphService;
  }

  private async _loadData(): Promise<void> {
    if (this._fetchInFlight || this._submitting) {
      return;
    }

    const s = this._getStrings();
    this._fetchInFlight = true;
    this._loading = true;
    this._errorState = false;
    this._justConfirmed = false;
    this._tone = 'warning';
    this._message = s.statusValidating;
    this._workLocationEval = undefined;
    this._deskEval = undefined;
    this.render();

    try {
      const extracted = extractPlaceIdFromSearch(
        window.location.search,
        this.properties.defaultPlaceId
      );

      if (extracted.source === 'none') {
        this._place = undefined;
        this._user = undefined;
        this._errorState = true;
        this._tone = 'error';
        this._message = s.statusMissingPlaceId;
        return;
      }

      if (!isValidPlaceId(extracted.placeId)) {
        this._place = undefined;
        this._user = undefined;
        this._errorState = true;
        this._tone = 'error';
        this._message = s.statusInvalidPlaceId(extracted.paramName);
        return;
      }

      const svc = await this._ensureGraphService();
      const [me, place] = await Promise.all([
        svc.getMe(),
        svc.resolvePlaceContext(extracted.placeId)
      ]);

      this._user = me;
      this._place = place;
      this._alsoUpdateOfficeLocation = Boolean(place.buildingPlaceId);
      const isRoom = place.requestedType === 'room';

      if (place.mode === 'workLocation') {
        const buildingId = place.buildingPlaceId || place.requestedPlaceId;
        const wlEval = await svc.evaluateWorkLocationState(buildingId);
        this._workLocationEval = wlEval;
        if (wlEval.isCheckedInAtTarget) {
          this._tone = 'success';
          this._message = s.statusOfficeAlready;
        } else {
          this._tone = 'info';
          this._message = s.statusOfficeReady;
        }
      } else if (place.mode === 'dropInDesk') {
        const deskEval = await svc.evaluateDeskState(place);
        this._deskEval = deskEval;
        if (place.buildingPlaceId) {
          const wlEval = await svc.evaluateWorkLocationState(place.buildingPlaceId);
          this._workLocationEval = wlEval;
          if (wlEval.isCheckedInAtTarget) {
            this._tone = 'success';
            this._message = isRoom
              ? s.statusDropInRoomAlreadyAtBuilding
              : s.statusDropInAlreadyAtBuilding;
          } else {
            this._tone = 'info';
            this._message = isRoom
              ? s.statusDropInRoomWithBuilding
              : s.statusDropInWithBuilding;
          }
        } else {
          this._tone = 'info';
          this._message = isRoom
            ? s.statusDropInRoomNoBuilding
            : s.statusDropInNoBuilding;
        }
      } else {
        const deskEval = await svc.evaluateDeskState(place);
        this._deskEval = deskEval;
        this._applyDeskEvaluationStatus(deskEval);
      }
    } catch (err) {
      this._errorState = true;
      this._tone = 'error';
      this._message = this._formatFriendlyError(err);
    } finally {
      this._fetchInFlight = false;
      this._loading = false;
      this.render();
    }
  }

  private _applyDeskEvaluationStatus(deskEval: IDeskCheckInEvaluation): void {
    const s = this._getStrings();
    const isRoom = this._isRoomPlace();
    switch (deskEval.state) {
      case 'scenarioA_ready':
        this._tone = 'info';
        this._message = isRoom ? s.statusRoomReady : s.statusDeskReady;
        break;
      case 'scenarioD_alreadyCheckedIn':
        this._tone = 'success';
        this._message = isRoom ? s.statusRoomAlready : s.statusDeskAlready;
        break;
      case 'scenarioB_noBookingFree':
        this._tone = 'info';
        this._message = isRoom ? s.statusRoomFreeNoBooking : s.statusDeskFreeNoBooking;
        break;
      case 'scenarioC_occupiedByOther':
        this._tone = 'warning';
        this._message = isRoom ? s.statusRoomOccupiedByOther : s.statusDeskOccupiedByOther;
        break;
      case 'upcomingToday':
        this._tone = 'info';
        this._message = isRoom ? s.statusRoomUpcoming : s.statusDeskUpcoming;
        break;
      case 'pendingResourceAccept':
        this._tone = 'warning';
        this._message = s.statusDeskPendingAccept;
        break;
      case 'dropInMode':
      default:
        this._tone = 'info';
        this._message = isRoom ? s.statusDropInRoomInfo : s.statusDropInInfo;
        break;
    }
  }

  private async _handleWorkLocationCheckIn(): Promise<void> {
    const buildingId = this._place?.buildingPlaceId || (this._place?.mode === 'workLocation' ? this._place.requestedPlaceId : '');
    if (
      !buildingId ||
      !this._graphService ||
      this._isBusy() ||
      this._workLocationEval?.isCheckedInAtTarget
    ) {
      return;
    }

    const s = this._getStrings();
    this._submitting = true;
    this._errorState = false;
    this._tone = 'warning';
    this._message = s.statusSubmittingOffice;
    this.render();

    try {
      const verified = await this._graphService.submitWorkLocationCheckIn(buildingId);
      this._workLocationEval = verified;

      if (verified.isCheckedInAtTarget) {
        this._justConfirmed = true;
        this._tone = 'success';
        this._message = s.statusOfficeConfirmed;
      } else {
        this._errorState = true;
        this._tone = 'error';
        this._message = s.statusOfficeUnconfirmed;
      }
    } catch (err) {
      this._errorState = true;
      this._tone = 'error';
      this._message = this._formatFriendlyError(err);
    } finally {
      this._submitting = false;
      this.render();
    }
  }

  private async _handleDeskCheckIn(): Promise<void> {
    const activeBooking = this._deskEval?.activeBooking;
    if (
      !this._place ||
      !this._graphService ||
      !activeBooking ||
      this._isBusy() ||
      this._deskEval?.state !== 'scenarioA_ready'
    ) {
      return;
    }

    const s = this._getStrings();
    const isRoom = this._isRoomPlace();
    this._submitting = true;
    this._errorState = false;
    this._tone = 'warning';
    this._message = isRoom ? s.statusSubmittingRoom : s.statusSubmittingDesk;
    this.render();

    try {
      const alsoSetOffice = this._alsoUpdateOfficeLocation && Boolean(this._place.buildingPlaceId);
      const result = await this._graphService.submitDeskCheckIn(
        this._place,
        activeBooking.iCalUId,
        alsoSetOffice
      );
      this._deskEval = result.evaluation;

      if (result.confirmed) {
        this._justConfirmed = true;
        if (alsoSetOffice && result.officeLocationUpdated) {
          this._tone = 'success';
          this._message = isRoom
            ? s.statusRoomConfirmedWithOffice
            : s.statusDeskConfirmedWithOffice;
        } else if (alsoSetOffice && result.officeLocationError) {
          this._tone = 'warning';
          const failedPrefix = isRoom
            ? s.statusRoomConfirmedOfficeFailed
            : s.statusDeskConfirmedOfficeFailed;
          this._message = `${failedPrefix} (${result.officeLocationError})`;
        } else {
          this._tone = 'success';
          this._message = isRoom ? s.statusRoomConfirmed : s.statusDeskConfirmed;
        }
      } else {
        this._errorState = true;
        this._tone = 'error';
        this._message = s.statusDeskUnconfirmed;
      }
    } catch (err) {
      this._errorState = true;
      this._tone = 'error';
      this._message = this._formatFriendlyError(err);
    } finally {
      this._submitting = false;
      this.render();
    }
  }

  private _describeCurrentLocation(): { label: string; detail: string } {
    const s = this._getStrings();
    const occ = this._workLocationEval?.occurrence;
    if (!occ) {
      return { label: s.locationNoneTitle, detail: s.locationNoneDetail };
    }

    const locType = (occ.workLocationType || '').toLowerCase();
    const range = occ.start?.dateTime && occ.end?.dateTime
      ? `${occ.start.dateTime.slice(11, 16)}–${occ.end.dateTime.slice(11, 16)}`
      : '';

    if (locType === 'office') {
      const targetBuildingId = this._place?.buildingPlaceId || '';
      const sameBuilding = Boolean(
        targetBuildingId &&
        (occ.placeId || '').toLowerCase() === targetBuildingId.toLowerCase()
      );
      return {
        label: sameBuilding
          ? s.locationOfficeSame(this._place?.buildingName || this._place?.displayName || '')
          : s.locationOfficeOther,
        detail: range ? s.locationWindowPrefix(range) : s.locationTodayFallback
      };
    }

    if (locType === 'remote') {
      return {
        label: s.locationRemote,
        detail: range ? s.locationWindowPrefix(range) : s.locationRemoteFallback
      };
    }

    return {
      label: s.locationUnspecified,
      detail: range ? s.locationWindowPrefix(range) : s.locationUnspecifiedFallback
    };
  }

  private _renderOfficeInfoBlocks(): string {
    const s = this._getStrings();
    const parts: string[] = [];

    if (this._place) {
      const buildingTitle = this._place.buildingName || this._place.displayName;
      const floorHtml = this._place.requestedType === 'floor' && this._place.floorName
        ? `<div class="${styles.infoMeta}">${escape(s.labelFloorQr)}: ${escape(this._place.floorName)}</div>`
        : '';
      const addrHtml = this._place.addressText
        ? `<div class="${styles.infoMeta}">${escape(this._place.addressText)}</div>`
        : '';

      parts.push(`
        <div class="${styles.infoItem}">
          <div class="${styles.infoLabel}">${escape(s.labelBuilding)}</div>
          <div class="${styles.infoValue}">${escape(buildingTitle)}</div>
          ${floorHtml}
          ${addrHtml}
        </div>`);
    }

    if (this._user) {
      parts.push(`
        <div class="${styles.infoItem}">
          <div class="${styles.infoLabel}">${escape(s.labelUser)}</div>
          <div class="${styles.infoValue}">${escape(this._user.displayName)}</div>
          <div class="${styles.infoMeta}">${escape(this._user.userPrincipalName)}</div>
        </div>`);
    }

    if (this._workLocationEval) {
      const currentLoc = this._describeCurrentLocation();
      parts.push(`
        <div class="${styles.infoItem}">
          <div class="${styles.infoLabel}">${escape(s.labelCurrentLocation(this._workLocationEval.localDate))}</div>
          <div class="${styles.infoValue}">${escape(currentLoc.label)}</div>
          <div class="${styles.infoMeta}">${escape(currentLoc.detail)}</div>
        </div>`);
    }

    return parts.join('');
  }

  private _renderDeskInfoBlocks(): string {
    const s = this._getStrings();
    const parts: string[] = [];

    if (this._place) {
      const placeLabel = this._place.requestedType === 'room' ? s.labelRoom : s.labelDesk;
      const hierarchySegments: string[] = [];
      if (this._place.buildingName) {
        hierarchySegments.push(this._place.buildingName);
      }
      if (this._place.floorName) {
        hierarchySegments.push(this._place.floorName);
      }
      if (this._place.sectionName) {
        hierarchySegments.push(this._place.sectionName);
      }
      const hierarchyHtml = hierarchySegments.length > 0
        ? `<div class="${styles.hierarchyPath}">${escape(hierarchySegments.join(' · '))}</div>`
        : '';
      const addrHtml = this._place.addressText
        ? `<div class="${styles.infoMeta}">${escape(this._place.addressText)}</div>`
        : '';

      parts.push(`
        <div class="${styles.infoItem}">
          <div class="${styles.infoLabel}">${escape(placeLabel)}</div>
          <div class="${styles.infoValue}">${escape(this._place.displayName)}</div>
          ${hierarchyHtml}
          ${addrHtml}
        </div>`);
    }

    if (this._user) {
      parts.push(`
        <div class="${styles.infoItem}">
          <div class="${styles.infoLabel}">${escape(s.labelUser)}</div>
          <div class="${styles.infoValue}">${escape(this._user.displayName)}</div>
          <div class="${styles.infoMeta}">${escape(this._user.userPrincipalName)}</div>
        </div>`);
    }

    if (this._deskEval) {
      if (this._deskEval.state === 'scenarioA_ready' && this._deskEval.activeBooking) {
        const range = this._formatLocalTimeRange(
          this._deskEval.activeBooking.startUtc,
          this._deskEval.activeBooking.endUtc
        );
        parts.push(`
          <div class="${styles.bookingCard}">
            <div class="${styles.infoLabel}">${escape(s.labelActiveBooking)}</div>
            <div class="${styles.infoValue}">${escape(this._deskEval.activeBooking.subject)}</div>
            ${range ? `<div class="${styles.bookingTime}">${escape(range)}</div>` : ''}
          </div>`);
      } else if (this._deskEval.state === 'scenarioD_alreadyCheckedIn') {
        const booking = this._deskEval.activeBooking;
        const range = booking
          ? this._formatLocalTimeRange(booking.startUtc, booking.endUtc)
          : '';
        const claim = this._deskEval.existingClaim;
        const registeredAt = claim?.createdDateTime
          ? this._formatLocalDateTime(claim.createdDateTime)
          : '';
        const methodText = claim?.checkInMethod || '';

        parts.push(`
          <div class="${styles.bookingCard} ${styles.bookingCardConfirmed}">
            <div class="${styles.infoLabel}">${escape(s.labelExistingClaim)}</div>
            ${booking ? `<div class="${styles.infoValue}">${escape(booking.subject)}</div>` : ''}
            ${range ? `<div class="${styles.bookingTime} ${styles.bookingTimeConfirmed}">${escape(range)}</div>` : ''}
            ${registeredAt ? `<div class="${styles.infoMeta}">${escape(s.labelRegisteredAt)}: ${escape(registeredAt)}</div>` : ''}
            ${methodText ? `<div class="${styles.infoMeta}">${escape(s.labelCheckInMethod)}: ${escape(methodText)}</div>` : ''}
          </div>`);
      } else if (this._deskEval.state === 'upcomingToday' && this._deskEval.upcomingBooking) {
        const range = this._formatLocalTimeRange(
          this._deskEval.upcomingBooking.startUtc,
          this._deskEval.upcomingBooking.endUtc
        );
        parts.push(`
          <div class="${styles.bookingCard}">
            <div class="${styles.infoLabel}">${escape(s.labelUpcomingBooking)}</div>
            <div class="${styles.infoValue}">${escape(this._deskEval.upcomingBooking.subject)}</div>
            ${range ? `<div class="${styles.bookingTime}">${escape(range)}</div>` : ''}
          </div>`);
      } else if (
        this._deskEval.state === 'pendingResourceAccept' &&
        this._deskEval.pendingAcceptanceBooking
      ) {
        const range = this._formatLocalTimeRange(
          this._deskEval.pendingAcceptanceBooking.startUtc,
          this._deskEval.pendingAcceptanceBooking.endUtc
        );
        parts.push(`
          <div class="${styles.bookingCard}">
            <div class="${styles.infoLabel}">${escape(s.labelPendingBooking)}</div>
            <div class="${styles.infoValue}">${escape(this._deskEval.pendingAcceptanceBooking.subject)}</div>
            ${range ? `<div class="${styles.bookingTime}">${escape(range)}</div>` : ''}
          </div>`);
      } else if (this._deskEval.state === 'dropInMode' && this._workLocationEval) {
        const currentLoc = this._describeCurrentLocation();
        parts.push(`
          <div class="${styles.infoItem}">
            <div class="${styles.infoLabel}">${escape(s.labelCurrentLocation(this._workLocationEval.localDate))}</div>
            <div class="${styles.infoValue}">${escape(currentLoc.label)}</div>
            <div class="${styles.infoMeta}">${escape(currentLoc.detail)}</div>
          </div>`);
      }
    }

    return parts.join('');
  }

  private _renderControls(): string {
    const s = this._getStrings();
    const isBusy = this._isBusy();
    const isRoom = this._isRoomPlace();
    const refreshButton = `
      <button type="button" id="btnRefreshStatus" class="${styles.secondaryButton}" ${isBusy ? 'disabled' : ''}>
        ${escape(s.btnRefresh)}
      </button>`;

    if (!this._place) {
      return `<div class="${styles.actions}">${refreshButton}</div>`;
    }

    if (this._place.mode === 'workLocation') {
      const alreadyChecked = Boolean(this._workLocationEval?.isCheckedInAtTarget);
      const disablePrimary = isBusy || this._errorState || alreadyChecked;
      const label = this._submitting
        ? s.btnSubmitting
        : alreadyChecked || this._justConfirmed
          ? s.btnConfirmed
          : s.btnOfficeCheckIn;

      return `
        <div class="${styles.actions}">
          <button type="button" id="btnOfficeCheckIn" class="${styles.primaryButton}" ${disablePrimary ? 'disabled' : ''}>
            ${escape(label)}
          </button>
          ${refreshButton}
        </div>`;
    }

    if (this._place.mode === 'dropInDesk') {
      if (!this._place.buildingPlaceId) {
        return `<div class="${styles.actions}">${refreshButton}</div>`;
      }
      const alreadyChecked = Boolean(this._workLocationEval?.isCheckedInAtTarget);
      const disablePrimary = isBusy || this._errorState || alreadyChecked;
      const label = this._submitting
        ? s.btnSubmitting
        : alreadyChecked || this._justConfirmed
          ? s.btnConfirmed
          : s.btnDropInPresence;

      return `
        <div class="${styles.actions}">
          <button type="button" id="btnDropInPresence" class="${styles.primaryButton}" ${disablePrimary ? 'disabled' : ''}>
            ${escape(label)}
          </button>
          ${refreshButton}
        </div>`;
    }

    const state = this._deskEval?.state;

    if (state === 'scenarioA_ready') {
      const checkboxHtml = this._place.buildingPlaceId
        ? `
          <label class="${styles.checkboxRow}" for="chkAlsoUpdateOffice">
            <input
              type="checkbox"
              id="chkAlsoUpdateOffice"
              class="${styles.checkboxInput}"
              ${this._alsoUpdateOfficeLocation ? 'checked' : ''}
              ${isBusy ? 'disabled' : ''}
            />
            <span class="${styles.checkboxLabel}">${escape(s.labelAlsoUpdateOffice)}</span>
          </label>`
        : '';

      const disablePrimary = isBusy || this._errorState;
      const label = this._submitting
        ? s.btnSubmitting
        : isRoom
          ? s.btnRoomCheckIn
          : s.btnDeskCheckIn;

      return `
        ${checkboxHtml}
        <div class="${styles.actions}">
          <button type="button" id="btnDeskCheckIn" class="${styles.primaryButton}" ${disablePrimary ? 'disabled' : ''}>
            ${escape(label)}
          </button>
          ${refreshButton}
        </div>`;
    }

    if (state === 'scenarioD_alreadyCheckedIn') {
      return `
        <div class="${styles.actions}">
          <button type="button" id="btnDeskCheckIn" class="${styles.primaryButton}" disabled>
            ${escape(s.btnConfirmed)}
          </button>
          ${refreshButton}
        </div>`;
    }

    if (state === 'scenarioB_noBookingFree') {
      const safePortalUrl = this._getSafePlacesPortalUrl();
      const portalLinkHtml = safePortalUrl
        ? `
          <a href="${escape(safePortalUrl)}" target="_blank" rel="noopener noreferrer" class="${styles.linkButton}">
            ${escape(s.btnOpenPlaces)}
          </a>`
        : '';

      return `
        <div class="${styles.actions}">
          ${portalLinkHtml}
          ${refreshButton}
        </div>`;
    }

    return `<div class="${styles.actions}">${refreshButton}</div>`;
  }

  public render(): void {
    const s = this._getStrings();
    const isDeskMode = Boolean(this._place && this._place.mode !== 'workLocation');
    const isRoom = this._isRoomPlace();
    const isDropIn = this._place?.mode === 'dropInDesk';

    const badgeText = !this._place
      ? s.badgeDefault
      : isDeskMode
        ? isRoom
          ? s.badgeRoom
          : s.badgeDesk
        : s.badgeOffice;
    const badgeClass = isDeskMode
      ? isRoom
        ? `${styles.badge} ${styles.badgeRoom}`
        : `${styles.badge} ${styles.badgeDesk}`
      : styles.badge;

    const titleText = !this._place
      ? s.titleDefault
      : isDeskMode
        ? isRoom
          ? s.titleRoom
          : s.titleDesk
        : s.titleOffice;

    const subtitleText = !this._place
      ? s.subtitleDefault
      : isDropIn
        ? isRoom
          ? s.subtitleDropInRoom
          : s.subtitleDropIn
        : isDeskMode
          ? isRoom
            ? s.subtitleRoom
            : s.subtitleDesk
          : s.subtitleOffice;

    const statusClass =
      this._tone === 'success'
        ? styles.statusSuccess
        : this._tone === 'error'
          ? styles.statusError
          : this._tone === 'warning'
            ? styles.statusWarning
            : styles.statusInfo;

    const infoBlocks = isDeskMode
      ? this._renderDeskInfoBlocks()
      : this._renderOfficeInfoBlocks();

    const footnote = isDeskMode ? s.footnoteDesk : s.footnoteOffice;

    this.domElement.innerHTML = `
      <section class="${styles.officeCheckIn}" aria-live="polite">
        <div class="${styles.card}">
          <header class="${styles.header}">
            <span class="${badgeClass}">${escape(badgeText)}</span>
            <h1 class="${styles.title}">${escape(titleText)}</h1>
            <p class="${styles.subtitle}">${escape(subtitleText)}</p>
          </header>

          <div class="${styles.statusBox} ${statusClass}" role="status">
            ${escape(this._message)}
          </div>

          <div class="${styles.infoList}">
            ${infoBlocks}
          </div>

          ${this._renderControls()}

          <p class="${styles.footnote}">
            ${escape(footnote)}
          </p>
        </div>
      </section>
    `;

    const btnOffice = this.domElement.querySelector<HTMLButtonElement>('#btnOfficeCheckIn');
    if (btnOffice && !btnOffice.disabled) {
      btnOffice.addEventListener('click', () => {
        if (this._isBusy()) {
          return;
        }
        this._handleWorkLocationCheckIn().catch(() => undefined);
      });
    }

    const btnDropIn = this.domElement.querySelector<HTMLButtonElement>('#btnDropInPresence');
    if (btnDropIn && !btnDropIn.disabled) {
      btnDropIn.addEventListener('click', () => {
        if (this._isBusy()) {
          return;
        }
        this._handleWorkLocationCheckIn().catch(() => undefined);
      });
    }

    const btnDesk = this.domElement.querySelector<HTMLButtonElement>('#btnDeskCheckIn');
    if (btnDesk && !btnDesk.disabled) {
      btnDesk.addEventListener('click', () => {
        if (this._isBusy()) {
          return;
        }
        this._handleDeskCheckIn().catch(() => undefined);
      });
    }

    const chkOffice = this.domElement.querySelector<HTMLInputElement>('#chkAlsoUpdateOffice');
    if (chkOffice) {
      chkOffice.addEventListener('change', () => {
        if (this._isBusy()) {
          return;
        }
        this._alsoUpdateOfficeLocation = chkOffice.checked;
      });
    }

    const btnRefresh = this.domElement.querySelector<HTMLButtonElement>('#btnRefreshStatus');
    if (btnRefresh && !btnRefresh.disabled) {
      btnRefresh.addEventListener('click', () => {
        if (this._isBusy()) {
          return;
        }
        this._loadData().catch(() => undefined);
      });
    }
  }

  protected get dataVersion(): Version {
    return Version.parse('1.0');
  }

  protected getPropertyPaneConfiguration(): IPropertyPaneConfiguration {
    const s = this._getStrings();
    return {
      pages: [
        {
          header: {
            description: s.propPageDescription
          },
          groups: [
            {
              groupName: s.propGroupName,
              groupFields: [
                PropertyPaneTextField('defaultPlaceId', {
                  label: s.propDefaultPlaceIdLabel,
                  onGetErrorMessage: (value: string): string => {
                    const trimmed = (value || '').trim();
                    if (!trimmed || isValidPlaceId(trimmed)) {
                      return '';
                    }
                    return s.propDefaultPlaceIdError;
                  }
                }),
                PropertyPaneTextField('placesPortalUrl', {
                  label: s.propPlacesPortalUrlLabel,
                  onGetErrorMessage: (value: string): string => {
                    const trimmed = (value || '').trim();
                    if (!trimmed || validateHttpsUrl(trimmed)) {
                      return '';
                    }
                    return s.propPlacesPortalUrlError;
                  }
                })
              ]
            }
          ]
        }
      ]
    };
  }
}
