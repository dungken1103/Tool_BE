import { Body, Controller, Delete, Get, Param, ParseIntPipe, Patch, Post, Put, Req, Res } from '@nestjs/common';
import { ConfigService } from '@nestjs/config';
import { ArrayMaxSize, IsArray, IsEmail, IsIn, IsOptional, IsString, MaxLength } from 'class-validator';
import type { CookieOptions, Response } from 'express';
import { AdminOnly, AllowPending, CurrentUser, Public, StaffOnly, readCookie } from './auth.guard';
import { AuthService } from './auth.service';
import { AuthRequest, SESSION_COOKIE, UserRole, UserStatus, UserView } from './auth.types';
import { allHttps, frontendOrigins } from '../common/origins';

class RegisterDto {
  @IsEmail({}, { message: 'Email không hợp lệ.' })
  email!: string;

  @IsString()
  @MaxLength(200)
  password!: string;

  @IsOptional()
  @IsString()
  @MaxLength(100)
  name?: string;
}

class LoginDto {
  @IsString()
  email!: string;

  @IsString()
  password!: string;
}

class UpdateUserDto {
  @IsOptional()
  @IsIn(['ADMIN', 'MANAGER', 'USER'])
  role?: UserRole;

  @IsOptional()
  @IsIn(['PENDING', 'ACTIVE', 'DISABLED'])
  status?: UserStatus;

  @IsOptional()
  @IsString()
  @MaxLength(100)
  name?: string;
}

class CreateUserDto {
  @IsEmail({}, { message: 'Email không hợp lệ.' })
  email!: string;

  @IsString()
  @MaxLength(200)
  password!: string;

  @IsOptional()
  @IsString()
  @MaxLength(100)
  name?: string;

  @IsOptional()
  @IsIn(['ADMIN', 'MANAGER', 'USER'])
  role?: UserRole;
}

class ChangePasswordDto {
  @IsOptional()
  @IsString()
  @MaxLength(200)
  currentPassword?: string;

  @IsString()
  @MaxLength(200)
  newPassword!: string;
}

class CompanyAccessDto {
  @IsArray()
  @ArrayMaxSize(5000)
  @IsString({ each: true })
  @MaxLength(100, { each: true })
  companyIds!: string[];
}

class ResetPasswordDto {
  @IsString()
  @MaxLength(200)
  newPassword!: string;
}

@Controller('auth')
export class AuthController {
  private readonly secureCookie: boolean;

  constructor(
    private readonly auth: AuthService,
    config: ConfigService,
  ) {
    // Cookie "secure" khi mọi địa chỉ trang web đều là https.
    this.secureCookie = allHttps(frontendOrigins(config.get<string>('FRONTEND_ORIGIN')));
  }

  private cookieOptions(maxAge?: number): CookieOptions {
    return { httpOnly: true, sameSite: 'lax', secure: this.secureCookie, path: '/', maxAge };
  }

  private async startSession(response: Response, user: UserView) {
    const { token, maxAgeMs } = await this.auth.createSession(user.id);
    response.cookie(SESSION_COOKIE, token, this.cookieOptions(maxAgeMs));
  }

  @Public()
  @Post('register')
  async register(@Body() body: RegisterDto, @Res({ passthrough: true }) response: Response) {
    const user = await this.auth.register(body.email, body.password, body.name || '');
    await this.startSession(response, user);
    return user;
  }

  @Public()
  @Post('login')
  async login(@Body() body: LoginDto, @Req() request: AuthRequest, @Res({ passthrough: true }) response: Response) {
    const user = await this.auth.login(body.email, body.password, request.ip || '');
    await this.startSession(response, user);
    return user;
  }

  @Public()
  @Post('logout')
  async logout(@Req() request: AuthRequest, @Res({ passthrough: true }) response: Response) {
    const token = readCookie(request.headers.cookie, SESSION_COOKIE);
    // Ghi nhật ký đúng người đăng xuất (API này không qua kiểm tra đăng nhập nên chưa có request.user).
    request.user = (await this.auth.userForSession(token)) || undefined;
    await this.auth.logout(token);
    response.clearCookie(SESSION_COOKIE, this.cookieOptions());
    return { ok: true };
  }

  /** Đăng xuất mọi thiết bị khác (giữ thiết bị đang dùng). */
  @Post('logout-all')
  async logoutAll(@CurrentUser() user: UserView, @Req() request: AuthRequest) {
    await this.auth.logoutAll(user.id, request.sessionToken);
    return { ok: true };
  }

  @Post('change-password')
  changePassword(@CurrentUser() user: UserView, @Req() request: AuthRequest, @Body() body: ChangePasswordDto) {
    return this.auth.changePassword(user.id, body.currentPassword || '', body.newPassword, request.sessionToken);
  }

  @AllowPending()
  @Get('me')
  me(@CurrentUser() user: UserView) {
    return user;
  }

  @AdminOnly()
  @Get('users')
  users() {
    return this.auth.listUsers();
  }

  @AdminOnly()
  @Post('users')
  createUser(@Body() body: CreateUserDto) {
    return this.auth.createUser(body.email, body.name || '', body.password, body.role || 'USER');
  }

  @AdminOnly()
  @Patch('users/:id')
  updateUser(@CurrentUser() actor: UserView, @Param('id', ParseIntPipe) id: number, @Body() body: UpdateUserDto) {
    return this.auth.updateUser(actor.id, id, body);
  }

  @AdminOnly()
  @Patch('users/:id/password')
  resetPassword(@CurrentUser() actor: UserView, @Param('id', ParseIntPipe) id: number, @Body() body: ResetPasswordDto) {
    return this.auth.resetPassword(actor.id, id, body.newPassword);
  }

  @AdminOnly()
  @Post('users/:id/logout')
  forceLogout(@CurrentUser() actor: UserView, @Param('id', ParseIntPipe) id: number) {
    return this.auth.forceLogout(actor.id, id);
  }

  @AdminOnly()
  @Delete('users/:id')
  removeUser(@CurrentUser() actor: UserView, @Param('id', ParseIntPipe) id: number) {
    return this.auth.removeUser(actor.id, id);
  }

  /** Phân quyền công ty: danh sách tài khoản kèm các công ty được phân (admin và quản lý xem / sửa). */
  @StaffOnly()
  @Get('access')
  access() {
    return this.auth.listCompanyAccess();
  }

  @StaffOnly()
  @Put('access/:id')
  setAccess(@Param('id', ParseIntPipe) id: number, @Body() body: CompanyAccessDto) {
    return this.auth.setCompanyAccess(id, body.companyIds);
  }
}
