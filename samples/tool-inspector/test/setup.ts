import { setIconOptions } from '@fluentui/react';

// SharePoint registers Fluent UI's icons on every page. Tests have no SharePoint, so they skip the icons
// and the warning Fluent UI prints for each one.
setIconOptions({ disableWarnings: true });
