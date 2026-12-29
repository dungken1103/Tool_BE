import { Module } from '@nestjs/common';
import { TaxPortalController } from './taxportal.controller';
import { TaxPortalService } from './taxportal.service';
import { CompanyModule } from '../../company/company.module';
import { ExportService } from '../../export/export.service';

@Module({
  imports: [CompanyModule],
  controllers: [TaxPortalController],
  providers: [TaxPortalService, ExportService],
  // Phiên hóa đơn (invoice-sessions) dùng chung các lượt trong bộ nhớ của TaxPortalService.
  exports: [TaxPortalService],
})
export class TaxPortalModule {}
