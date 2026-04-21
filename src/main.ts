import { bootstrapApplication } from '@angular/platform-browser';

import { AppComponent } from './app/app.component';
import { initializeTrustedTypesDefaultPolicy } from './app/utils/trusted-types-bootstrap.util';

/**
 * アプリケーションを起動するエントリポイントです。
 */
initializeTrustedTypesDefaultPolicy();

bootstrapApplication(AppComponent).catch((error: unknown) => {
  // 起動失敗時の原因を把握しやすくするため、コンソールへ出力します。
  console.error(error);
});
