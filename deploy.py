import datetime, os, mimetypes, argparse, time, sys, subprocess, shutil
from pathlib import Path
import boto3

boto3.setup_default_session(profile_name='sciencesheet')

client_cloudfront = boto3.client('cloudfront')
client_s3 = boto3.client('s3')

dist_id = 'E3DFSHL8Y7BUET'
bucket_name = 'bullsheet.io'
dist_path = './dist'

def cloudfront_invalidate():
  caller_ref = str(datetime.datetime.now().timestamp())
  res = client_cloudfront.create_invalidation(
  DistributionId=dist_id,
  InvalidationBatch={
    'Paths': {
    'Quantity': 1,
    'Items': [
      '/*',
    ]
    },
    'CallerReference': caller_ref
  }
  )
  invalidation_id = res['Invalidation']['Id']
  print(f'Invalidation ID: {invalidation_id}')
  while not get_invalidation(invalidation_id): time.sleep(10)

def get_invalidation(id):
  res = client_cloudfront.get_invalidation(
    DistributionId=dist_id,
    Id=id
  )
  print(res['Invalidation'])
  return res['Invalidation']['Status'] == 'Completed'

def s3_upload(src_dir):
  for (src, _, files) in os.walk(src_dir):
    for file in files:
      relative_path = Path(src) / file
      obj_name = relative_path.relative_to(src_dir)
      mimetype, _ = mimetypes.guess_type(relative_path)
      ExtraArgs={'ACL': 'public-read'}
      if mimetype: ExtraArgs['ContentType'] = mimetype

      print(f'Uploading: {obj_name} ({mimetype})')
      client_s3.upload_file(
        str(relative_path), bucket_name, str(obj_name),
        ExtraArgs=ExtraArgs
      )

def s3_cleanup():
  s3 = boto3.resource('s3')
  bucket = s3.Bucket(bucket_name)
  bucket.objects.all().delete()

def get_args():
  parser = argparse.ArgumentParser()
  parser.add_argument('-b', '--build', action='store_true', help='build')
  parser.add_argument('-u', '--upload', action='store_true', help='upload')
  parser.add_argument('-c', '--cleanup', action='store_true', help='cleanup')
  parser.add_argument('-i', '--invalidate', action='store_true', help='invalidate CloudFront')
  return parser.parse_args()

if __name__ == '__main__':
  args = get_args()
  if args.build:
    if Path(dist_path).is_dir():
      shutil.rmtree(dist_path)
    subprocess.run('npm run build'.split())
  
  if args.cleanup:
    print(f'Cleaning up S3 bucket: {bucket_name}')
    s3_cleanup()

  if args.upload:
    print(f'Uploading to S3 bucket: {bucket_name}')
    s3_upload(dist_path)
  
  if args.invalidate:
    cloudfront_invalidate()
