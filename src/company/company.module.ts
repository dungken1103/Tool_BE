import { Module } from '@nestjs/common';
import { CompanyController } from './company.controller';
import { CompanyService } from './company.service';

@Module({
  controllers: [CompanyController],
  providers: [CompanyService],
  // Đẩy lượt lấy hóa đơn cần biết MST công ty đã gắn.
  exports: [CompanyService],
})
export class CompanyModule {}
