import { Module } from '@nestjs/common';
import { TaxPortalModule } from '../taxportal/taxportal.module';
import { InvoiceSessionsController } from './invoice-sessions.controller';
import { InvoiceSessionsService } from './invoice-sessions.service';

@Module({
  imports: [TaxPortalModule],
  controllers: [InvoiceSessionsController],
  providers: [InvoiceSessionsService],
})
export class InvoiceSessionsModule {}
