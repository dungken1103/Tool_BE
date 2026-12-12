import { Controller, Delete, Get, Param, Post, Res, UploadedFile, UseInterceptors } from '@nestjs/common';
import { FileInterceptor } from '@nestjs/platform-express';
import type { Response } from 'express';
import { memoryStorage } from 'multer';
import { AdminOnly, CurrentUser } from '../auth/auth.guard';
import type { UserView } from '../auth/auth.types';
import { ExtensionsService } from './extensions.service';

@Controller('extensions')
export class ExtensionsController {
  constructor(private readonly extensions: ExtensionsService) {}

  @Get()
  list() {
    return this.extensions.list();
  }

  @Get(':slot/download')
  async download(@Param('slot') slot: string, @Res() response: Response) {
    const file = await this.extensions.file(slot);
    response.download(file.path, file.name, { dotfiles: 'allow' });
  }

  @AdminOnly()
  @Post(':slot')
  @UseInterceptors(FileInterceptor('file', { storage: memoryStorage(), limits: { fileSize: 10 * 1024 * 1024 } }))
  upload(@Param('slot') slot: string, @UploadedFile() file: Express.Multer.File | undefined, @CurrentUser() user: UserView) {
    return this.extensions.save(slot, file?.buffer, user.email);
  }

  @AdminOnly()
  @Delete(':slot')
  remove(@Param('slot') slot: string) {
    return this.extensions.remove(slot);
  }
}
