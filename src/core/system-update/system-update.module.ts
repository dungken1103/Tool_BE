import { Module } from '@nestjs/common';
import { SystemUpdateController } from './system-update.controller';
import { SystemStatsService } from './system-stats.service';
import { SystemUpdateService } from './system-update.service';

@Module({
  controllers: [SystemUpdateController],
  providers: [SystemUpdateService, SystemStatsService],
})
export class SystemUpdateModule {}
