export interface IUser {
  id: string;
  displayName: string;
  mail: string;
  department: string;

  jobTitle?: string;
  mobilePhone?: string;
  officeLocation?: string;

  photoUrl?: string;
}