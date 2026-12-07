import { Module } from '@nestjs/common';
import { LaborController } from './labor.controller';
import { LaborService } from './labor.service';
import { SurnamesService } from './surnames.service';

@Module({
  controllers: [LaborController],
  providers: [LaborService, SurnamesService],
})
export class LaborModule {}
