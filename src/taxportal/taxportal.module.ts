import { Module } from '@nestjs/common';
import { TaxPortalController } from './taxportal.controller';
import { TaxPortalService } from './taxportal.service';

@Module({
  controllers: [TaxPortalController],
  providers: [TaxPortalService],
})
export class TaxPortalModule {}
