import * as React from 'react';
import styles from './DepartmentUserPicker.module.scss';

import { IDepartmentUserPickerProps } from './IDepartmentUserPickerProps';
import GraphService from '../services/GraphService';
import { IUser } from '../interfaces/IUser';

import {
  PeoplePicker,
  PrincipalType
} from '@pnp/spfx-controls-react/lib/PeoplePicker';

export interface IDepartmentUserPickerState {
  users: IUser[];
  departments: string[];

  selectedDepartment: string;
  filteredUsers: IUser[];

  selectedUserEmails: string[];

  loading: boolean;
}

export default class DepartmentUserPicker extends React.Component<
  IDepartmentUserPickerProps,
  IDepartmentUserPickerState
> {

  private graphService: GraphService;

  constructor(props: IDepartmentUserPickerProps) {
    super(props);

    this.graphService = new GraphService(props.graphClient);

    this.state = {
      users: [],
      departments: [],
      selectedDepartment: '',
      filteredUsers: [],
      selectedUserEmails: [],
      loading: true
    };
  }

  private getInitials(name: string): string {

  if (!name) {
    return 'U';
  }

  const parts = name.trim().split(' ');

  if (parts.length === 1) {
    return parts[0].charAt(0).toUpperCase();
  }

  return (
    parts[0].charAt(0) +
    parts[parts.length - 1].charAt(0)
  ).toUpperCase();
}

  public async componentDidMount(): Promise<void> {
    try {

      const users = await this.graphService.getUsers();

for (const user of users) {

  user.photoUrl =
    await this.graphService.getUserPhoto(
      user.id
    );
}

      const departments = users
        .map((user) => user.department)
        .filter((value, index, self) =>
          self.indexOf(value) === index
        )
        .sort();

      this.setState({
        users,
        departments,
        loading: false
      });

    } catch {

  this.setState({
    loading: false
  });
    }
  }

  private onDepartmentChange = (
    event: React.ChangeEvent<HTMLSelectElement>
  ): void => {

    const selectedDepartment = event.target.value;

    const filteredUsers = this.state.users.filter(
      (user) => user.department === selectedDepartment
    );

    const selectedUserEmails = filteredUsers
      .filter((user) => user.mail)
      .map((user) => user.mail);

    this.setState({
      selectedDepartment,
      filteredUsers,
      selectedUserEmails
    });
  };

  public render(): React.ReactElement<IDepartmentUserPickerProps> {

  return (
    <div className={styles.departmentUserPicker}>

      <div className={styles.wrapper}>

        {this.state.loading ? (

          <div className={styles.loading}>
            Loading Users...
          </div>

        ) : (

          <>

            {/* Header */}

            <div className={styles.headerSection}>

              <div className={styles.headerLeft}>

                <div className={styles.headerIcon}>
                   DP
                </div>

                <div>

                  <h2>Department User Picker</h2>

                  <div className={styles.pageDescription}>
                    Select a department to automatically load associated users from Microsoft 365.
                  </div>

                </div>

              </div>

              <div className={styles.msBadge}>
                Data from Microsoft 365
              </div>

            </div>

            {/* Stats */}

            <div className={styles.statsContainer}>

              <div className={styles.statCard}>

                <div className={styles.statValue}>
                  {this.state.users.length}
                </div>

                <div className={styles.statLabel}>
                  Total Users
                </div>

              </div>

<div className={styles.statCard}>

  <div className={styles.statValue}>
    {this.state.departments.length}
  </div>

  <div className={styles.statLabel}>
    Departments
  </div>

</div>

            </div>

            {/* Selection Section */}

            <div className={styles.selectionCard}>

              <div className={styles.topBar}>

                <div className={styles.field}>

                  <label>

                    <span className={styles.stepNumber}>
                      1
                    </span>

                    Select Department

                  </label>

                  <select
                   aria-label="Department"
                   value={this.state.selectedDepartment}
                   onChange={this.onDepartmentChange}
                  >

                    <option value="">
                      Select Department
                    </option>

                    {this.state.departments.map((department) => (

                      <option
                        key={department}
                        value={department}
                      >
                        {department}
                      </option>

                    ))}

                  </select>

                </div>

                <div className={styles.field}>

                  <label>

                    <span className={styles.stepNumber}>
                      2
                    </span>

                    Users

                    <span className={styles.autoTag}>
                      Auto-populated
                    </span>

                  </label>

                  <PeoplePicker
                    key={this.state.selectedDepartment}
                    context={this.props.context}
                    titleText=""
                    personSelectionLimit={100}
                    principalTypes={[PrincipalType.User]}
                    defaultSelectedUsers={
                      this.state.selectedUserEmails
                    }
                  />

                </div>

              </div>

            </div>

            {/* Selected Users */}

            {this.state.selectedDepartment && (

              <div className={styles.selectedUsersSection}>

                <div className={styles.selectedUsersHeader}>

                  <div>

                    Selected Users
                    ({this.state.filteredUsers.length})

                  </div>

                </div>

                <div className={styles.userChipContainer}>

                  {this.state.filteredUsers
                    .slice(0, 6)
                    .map((user) => (

                      <div
                        key={user.id}
                        className={styles.userChip}
                      >
                        <img
  src={user.photoUrl}
  alt={user.displayName}
  className={styles.chipAvatar}
  onError={(e) => {

    const img =
      e.target as HTMLImageElement;

    img.style.display = 'none';

    const fallback =
      img.nextElementSibling as HTMLElement;

    if (fallback) {
      fallback.style.display = 'flex';
    }
  }}
/>

<div
  className={styles.avatarFallback}
  style={{ display: 'none' }}
>
  {this.getInitials(user.displayName)}
</div>

                        <div>

                          <div
                            className={styles.chipName}
                          >
                            {user.displayName}
                          </div>

                          <div
                            className={styles.chipEmail}
                          >
                            {user.mail}
                          </div>

                        </div>

                      </div>

                  ))}

                  {this.state.filteredUsers.length > 6 && (

                    <div
                      className={styles.moreUsersChip}
                    >

                      +
                      {this.state.filteredUsers.length - 6}

                      {' '}Additional Users

                    </div>

                  )}

                </div>

              </div>

            )}

          </>

        )}

      </div>

    </div>
  );
}
}