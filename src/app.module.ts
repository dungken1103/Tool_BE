import { Module } from '@nestjs/common';
import { ConfigModule } from '@nestjs/config';
import { AuditModule } from './audit/audit.module';
import { AuthModule } from './auth/auth.module';
import { CompanyModule } from './company/company.module';
import { DatabaseModule } from './database/database.service';
import { ExportModule } from './export/export.module';
import { FeaturesModule } from './features/features.module';
import { GeminiModule } from './gemini/gemini.module';
import { InvoiceModule } from './invoice/invoice.module';
import { KeysModule } from './keys/keys.module';
import { InvoiceSessionsModule } from './invoice-sessions/invoice-sessions.module';
import { LaborModule } from './labor/labor.module';
import { SessionsModule } from './sessions/sessions.module';
import { StatementModule } from './statement/statement.module';
import { TaxPortalModule } from './taxportal/taxportal.module';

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
    LaborModule,
    InvoiceSessionsModule,
  ],
})
export class AppModule {}
