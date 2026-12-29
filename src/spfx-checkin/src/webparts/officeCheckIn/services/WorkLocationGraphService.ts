import type { MSGraphClientV3 } from '@microsoft/sp-http';
import {
  IGraphUserProfile,
  IWorkLocationOccurrence,
  PlacesHybridGraphService,
  getTodayUtcRange,
  isValidPlaceId
} from './PlacesHybridGraphService';

export type { IGraphUserProfile, IWorkLocationOccurrence };
export { isValidPlaceId, getTodayUtcRange };

export interface IResolvedOfficePlace {
  requestedPlaceId: string;
  requestedType: 'building' | 'floor';
  buildingPlaceId: string;
  buildingName: string;
  floorName?: string;
  addressText?: string;
}

export interface ITodayWorkLocationResult {
  localDate: string;
  startUtc: string;
  endUtc: string;
  occurrence?: IWorkLocationOccurrence;
}

/**
 * Wrapper de compatibilidade delegando para PlacesHybridGraphService.
 * Mantém a API anterior intacta até que a WebPart seja atualizada para o modo híbrido completo.
 */
export class WorkLocationGraphService {
  private readonly _hybrid: PlacesHybridGraphService;

  public constructor(client: MSGraphClientV3) {
    this._hybrid = new PlacesHybridGraphService(client);
  }

  public getMe(): Promise<IGraphUserProfile> {
    return this._hybrid.getMe();
  }

  public async resolveOfficePlace(rawPlaceId: string): Promise<IResolvedOfficePlace> {
    const context = await this._hybrid.resolvePlaceContext(rawPlaceId);

    if (context.requestedType !== 'building' && context.requestedType !== 'floor') {
      throw new Error(
        'O código informado não corresponde a um prédio nem a um andar válido no Microsoft Places.'
      );
    }

    if (!context.buildingPlaceId || !isValidPlaceId(context.buildingPlaceId)) {
      throw new Error('O andar informado não possui vínculo válido (parentId) com um prédio.');
    }

    return {
      requestedPlaceId: context.requestedPlaceId,
      requestedType: context.requestedType,
      buildingPlaceId: context.buildingPlaceId,
      buildingName: context.buildingName || context.displayName,
      floorName: context.floorName,
      addressText: context.addressText
    };
  }

  public getTodayWorkLocation(): Promise<ITodayWorkLocationResult> {
    return this._hybrid.getTodayWorkLocation();
  }

  public async setCurrentOfficeLocation(buildingPlaceId: string): Promise<void> {
    await this._hybrid.submitWorkLocationCheckIn(buildingPlaceId);
  }
}
