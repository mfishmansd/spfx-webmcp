/** A user or group as SharePoint returns it from role assignments, site users and group members. */
export interface Principal {
  readonly Id: number;
  readonly Title: string;
  readonly LoginName: string;
  readonly PrincipalType: number;
  readonly Email?: string;
  readonly IsShareByEmailGuestUser?: boolean;
  readonly IsEmailAuthenticationGuestUser?: boolean;
}

export type PrincipalKind =
  | 'user'
  | 'sharePointGroup'
  | 'microsoft365Group'
  | 'securityGroup'
  | 'distributionList'
  | 'everyone'
  | 'everyoneExceptExternalUsers';

export interface DescribedPrincipal {
  readonly name: string;
  readonly type: PrincipalKind;
  readonly email?: string;
  /** Only present when true: a guest from outside the organization. */
  readonly external?: true;
}

const USER = 1;
const DISTRIBUTION_LIST = 2;
const SHAREPOINT_GROUP = 8;

/** Matches the sign-in names of guests, for `$filter` on site users. */
export const EXTERNAL_USER_FILTER = "substringof('#ext#',LoginName) or substringof('urn:spo:guest',LoginName)";

export function isExternal(principal: Principal): boolean {
  const login = principal.LoginName.toLowerCase();
  return (
    principal.IsShareByEmailGuestUser === true ||
    principal.IsEmailAuthenticationGuestUser === true ||
    login.includes('#ext#') ||
    login.includes('urn:spo:guest')
  );
}

/** Directory groups whose members SharePoint cannot list. */
export function isDirectoryGroup(kind: PrincipalKind): boolean {
  return kind === 'microsoft365Group' || kind === 'securityGroup' || kind === 'distributionList';
}

function kindOf(principal: Principal): PrincipalKind {
  if (principal.PrincipalType === USER) {
    return 'user';
  }
  if (principal.PrincipalType === SHAREPOINT_GROUP) {
    return 'sharePointGroup';
  }
  if (principal.PrincipalType === DISTRIBUTION_LIST) {
    return 'distributionList';
  }
  // SharePoint tells these claims apart only by sign-in name.
  const login = principal.LoginName.toLowerCase();
  if (login === 'c:0(.s|true') {
    return 'everyone';
  }
  if (login.includes('spo-grid-all-users')) {
    return 'everyoneExceptExternalUsers';
  }
  return login.includes('federateddirectoryclaimprovider') ? 'microsoft365Group' : 'securityGroup';
}

export function describePrincipal(principal: Principal): DescribedPrincipal {
  const type = kindOf(principal);
  return {
    name: principal.Title,
    type,
    ...(principal.Email ? { email: principal.Email } : {}),
    ...(type === 'user' && isExternal(principal) ? { external: true as const } : {})
  };
}
