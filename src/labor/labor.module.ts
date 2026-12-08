import { Module } from '@nestjs/common';
import { LaborController } from './labor.controller';
import { LaborService } from './labor.service';
import { SurnamesService } from './surnames.service';
import { LaborSettingsService } from './labor-settings.service';

@Module({
  controllers: [LaborController],
  providers: [LaborService, SurnamesService, LaborSettingsService],
})
export class LaborModule {}
