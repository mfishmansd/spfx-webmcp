import * as React from 'react';
import type { Contact } from './contacts';

export interface TeamContactsProps {
  readonly loadContacts: () => Promise<Contact[]>;
}

export function TeamContacts({ loadContacts }: TeamContactsProps): React.ReactElement {
  const [contacts, setContacts] = React.useState<Contact[] | undefined>();
  const [failed, setFailed] = React.useState(false);

  React.useEffect(() => {
    let active = true;
    loadContacts().then(
      (result) => active && setContacts(result),
      () => active && setFailed(true)
    );
    return () => {
      active = false;
    };
  }, [loadContacts]);

  return (
    <section>
      <h2>Team contacts</h2>
      {failed && <p role="alert">The contacts could not be loaded.</p>}
      {!failed && !contacts && <p>Loading…</p>}
      {contacts?.length === 0 && <p>There are no contacts on this site yet.</p>}
      <ul>
        {contacts?.map(({ name, email }) => (
          <li key={email}>
            {name} (<a href={`mailto:${email}`}>{email}</a>)
          </li>
        ))}
      </ul>
    </section>
  );
}
