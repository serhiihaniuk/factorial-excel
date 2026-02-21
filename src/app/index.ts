import React from 'react';
import { createRoot } from 'react-dom/client';
import { officeInit } from './office-init';
import { TaskPane } from '@widgets/task-pane';

officeInit();

const rootEl = document.getElementById('root');
if (rootEl) {
  const root = createRoot(rootEl);
  root.render(React.createElement(TaskPane));
}
