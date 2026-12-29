import { Module } from '@nestjs/common';
import { ConfigModule } from '@nestjs/config';
import { AuditModule } from './core/audit/audit.module';
import { AuthModule } from './core/auth/auth.module';
import { CompanyModule } from './company/company.module';
import { CompareModule } from './compare/compare.module';
import { DebtModule } from './debt/debt.module';
import { DatabaseModule } from './core/database/database.service';
import { ExportModule } from './export/export.module';
import { ExtensionsModule } from './core/extensions/extensions.module';
import { SystemUpdateModule } from './core/system-update/system-update.module';
import { FeaturesModule } from './core/features/features.module';
import { GeminiModule } from './core/gemini/gemini.module';
import { InvoiceModule } from './invoice/invoice/invoice.module';
import { KeysModule } from './core/keys/keys.module';
import { InvoiceSessionsModule } from './invoice/invoice-sessions/invoice-sessions.module';
import { LaborModule } from './labor/labor.module';
import { SessionsModule } from './statement/sessions/sessions.module';
import { StatementModule } from './statement/statement/statement.module';
import { StockIssueModule } from './stock-issue/stock-issue.module';
import { TaxPortalModule } from './invoice/taxportal/taxportal.module';

@Module({
  imports: [
    ConfigModule.forRoot({ isGlobal: true }),
    DatabaseModule,
    AuditModule,
    AuthModule,
    KeysModule,
    GeminiModule,
    StatementModule,
    InvoiceModule,
    CompanyModule,
    ExportModule,
    SessionsModule,
    TaxPortalModule,
    FeaturesModule,
    ExtensionsModule,
    SystemUpdateModule,
    CompareModule,
    DebtModule,
    LaborModule,
    StockIssueModule,
    InvoiceSessionsModule,
  ],
})
export class AppModule {}
