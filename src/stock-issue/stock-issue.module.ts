import { Module } from '@nestjs/common';
import { StockIssueController } from './stock-issue.controller';
import { StockIssueService } from './stock-issue.service';

@Module({
  controllers: [StockIssueController],
  providers: [StockIssueService],
})
export class StockIssueModule {}
