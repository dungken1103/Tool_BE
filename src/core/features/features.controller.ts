import { Body, Controller, Get, Param, Put } from '@nestjs/common';
import { IsBoolean } from 'class-validator';
import { AdminOnly } from '../auth/auth.guard';
import { FeaturesService } from './features.service';

class SetVisibleDto {
  @IsBoolean()
  visible!: boolean;
}

@Controller('features')
export class FeaturesController {
  constructor(private readonly features: FeaturesService) {}

  @Get()
  list() {
    return this.features.list();
  }

  /** Card nào hiện cho tài khoản admin (cài ở menu Tính năng). */
  @Get('admin')
  listAdmin() {
    return this.features.listAdmin();
  }

  @AdminOnly()
  @Put('admin/:id')
  setAdmin(@Param('id') id: string, @Body() body: SetVisibleDto) {
    return this.features.setAdmin(id, body.visible);
  }

  @AdminOnly()
  @Put(':id')
  set(@Param('id') id: string, @Body() body: SetVisibleDto) {
    return this.features.set(id, body.visible);
  }
}
