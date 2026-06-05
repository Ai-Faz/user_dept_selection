import { MSGraphClient } from '@microsoft/sp-http';
import { IUser } from '../interfaces/IUser';

export default class GraphService {

  constructor(
    private graphClient: MSGraphClient
  ) {}

  public async getUsers(): Promise<IUser[]> {

    const response = await this.graphClient
      .api('/users')
      .select(
        'id,displayName,mail,department,jobTitle,mobilePhone,officeLocation'
      )
      .top(999)
      .get();

    return response.value.map((user: any) => ({

      id: user.id,

      displayName: user.displayName || '',

      mail: user.mail || '',

      department: user.department || 'Unassigned',

      jobTitle: user.jobTitle || '',

      mobilePhone: user.mobilePhone || '',

      officeLocation: user.officeLocation || ''

    }));
  }

  public async getUserPhoto(
    userId: string
  ): Promise<string> {

    try {

      return `https://graph.microsoft.com/v1.0/users/${userId}/photo/$value`;

    } catch {

      return '';
    }
  }
}